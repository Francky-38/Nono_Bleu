#Requires -Version 5.1
<#
.SYNOPSIS
    Genere Plani_prod.html a partir des donnees _DATA et de la configuration _CONFIG\plani_prod.ps1.
    Script brut, sans interface : le journal s'affiche dans la console.
    Racine = dossier parent du dossier du script (Nono_bleu ou Plani_prod).
    L'interface est dans Maj_Plani_IHM.ps1, qui charge ce script avec -NoRun.
.PARAMETER NoRun
    Charge les fonctions sans lancer le traitement (utilise par Maj_Plani_IHM.ps1).
#>

param([switch]$NoRun)

Add-Type -AssemblyName System.IO.Compression.FileSystem

if (-not ('Nono.PlaniCommandeIndex' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Nono
{
    public static class PlaniCommandeIndex
    {
        public static Dictionary<string, string> Empty()
        {
            return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        public static Dictionary<string, string> Load(Stream stream)
        {
            Dictionary<string, string> map = Empty();
            using (var reader = new StreamReader(stream, Encoding.UTF8, true, 65536, true))
            {
                var containers = new Stack<bool>();
                bool inString = false;
                bool escape = false;
                bool expectKey = false;
                bool inLiteral = false;
                int unicodeLeft = 0;
                int unicode = 0;
                int objectDepth = 0;
                var token = new StringBuilder();
                var literal = new StringBuilder();
                string key = null;
                string numero = null;
                string part = null;
                int raw;
                while ((raw = reader.Read()) != -1)
                {
                    char ch = (char)raw;
                    if (inString)
                    {
                        if (unicodeLeft > 0)
                        {
                            unicode = (unicode << 4) + Hex(ch);
                            unicodeLeft--;
                            if (unicodeLeft == 0)
                            {
                                token.Append((char)unicode);
                            }
                            continue;
                        }
                        if (escape)
                        {
                            escape = false;
                            if (ch == 'u')
                            {
                                unicodeLeft = 4;
                                unicode = 0;
                                continue;
                            }
                            token.Append(Unescape(ch));
                            continue;
                        }
                        if (ch == '\\')
                        {
                            escape = true;
                            continue;
                        }
                        if (ch == '"')
                        {
                            inString = false;
                            string text = token.ToString();
                            token.Length = 0;
                            if (expectKey)
                            {
                                key = text;
                                expectKey = false;
                            }
                            else if (objectDepth == 2)
                            {
                                Remember(key, text, ref numero, ref part);
                            }
                            continue;
                        }
                        token.Append(ch);
                        continue;
                    }

                    if (inLiteral)
                    {
                        if (IsLiteralChar(ch))
                        {
                            literal.Append(ch);
                            continue;
                        }
                        if (objectDepth == 2)
                        {
                            Remember(key, literal.ToString(), ref numero, ref part);
                        }
                        inLiteral = false;
                    }

                    if (ch == '"')
                    {
                        inString = true;
                        token.Length = 0;
                        continue;
                    }
                    if (ch == '{')
                    {
                        containers.Push(true);
                        objectDepth++;
                        if (objectDepth == 2)
                        {
                            numero = null;
                            part = null;
                        }
                        key = null;
                        expectKey = true;
                        continue;
                    }
                    if (ch == '[')
                    {
                        containers.Push(false);
                        expectKey = false;
                        continue;
                    }
                    if (ch == '}')
                    {
                        if (objectDepth == 2)
                        {
                            Store(map, part, numero);
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        if (objectDepth > 0)
                        {
                            objectDepth--;
                        }
                        key = null;
                        expectKey = false;
                        continue;
                    }
                    if (ch == ']')
                    {
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        continue;
                    }
                    if (ch == ':')
                    {
                        expectKey = false;
                        continue;
                    }
                    if (ch == ',')
                    {
                        expectKey = containers.Count > 0 && containers.Peek();
                        key = null;
                        continue;
                    }
                    if (!char.IsWhiteSpace(ch) && objectDepth == 2 && (key == "NumeroCommande" || key == "PartNbr"))
                    {
                        inLiteral = true;
                        literal.Length = 0;
                        literal.Append(ch);
                    }
                }
            }
            return map;
        }

        static void Remember(string key, string text, ref string numero, ref string part)
        {
            if (text == "null")
            {
                return;
            }
            if (key == "NumeroCommande")
            {
                numero = text;
            }
            else if (key == "PartNbr")
            {
                part = text;
            }
        }

        static void Store(Dictionary<string, string> map, string part, string numero)
        {
            if (string.IsNullOrEmpty(part) || string.IsNullOrEmpty(numero))
            {
                return;
            }
            string existing;
            if (!map.TryGetValue(part, out existing) || existing.Length == 0)
            {
                map[part] = numero;
                return;
            }
            string[] bits = existing.Split(new string[] { ", " }, StringSplitOptions.None);
            for (int i = 0; i < bits.Length; i++)
            {
                if (string.Equals(bits[i], numero, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }
            map[part] = existing + ", " + numero;
        }

        static bool IsLiteralChar(char ch)
        {
            return char.IsLetterOrDigit(ch) || ch == '+' || ch == '-' || ch == '.' ;
        }

        static char Unescape(char ch)
        {
            switch (ch)
            {
                case 'b': return '\b';
                case 'f': return '\f';
                case 'n': return '\n';
                case 'r': return '\r';
                case 't': return '\t';
                default: return ch;
            }
        }

        static int Hex(char ch)
        {
            if (ch >= '0' && ch <= '9') return ch - '0';
            if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
            if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
            return 0;
        }
    }
}
'@
}

if (-not ('Nono.PlaniMethodeIndex' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Nono
{
    public static class PlaniMethodeIndex
    {
        public static Dictionary<string, string> Empty()
        {
            return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        public static Dictionary<string, string> Load(Stream stream)
        {
            Dictionary<string, string> map = Empty();
            using (var reader = new StreamReader(stream, Encoding.UTF8, true, 65536, true))
            {
                var containers = new Stack<bool>();
                bool inString = false;
                bool escape = false;
                bool expectKey = false;
                bool inLiteral = false;
                int unicodeLeft = 0;
                int unicode = 0;
                int objectDepth = 0;
                int vansDepth = 0;
                var token = new StringBuilder();
                var literal = new StringBuilder();
                var vans = new List<string>();
                string key = null;
                string methode = null;
                int raw;
                while ((raw = reader.Read()) != -1)
                {
                    char ch = (char)raw;
                    if (inString)
                    {
                        if (unicodeLeft > 0)
                        {
                            unicode = (unicode << 4) + Hex(ch);
                            unicodeLeft--;
                            if (unicodeLeft == 0)
                            {
                                token.Append((char)unicode);
                            }
                            continue;
                        }
                        if (escape)
                        {
                            escape = false;
                            if (ch == 'u')
                            {
                                unicodeLeft = 4;
                                unicode = 0;
                                continue;
                            }
                            token.Append(Unescape(ch));
                            continue;
                        }
                        if (ch == '\\')
                        {
                            escape = true;
                            continue;
                        }
                        if (ch == '"')
                        {
                            inString = false;
                            string text = token.ToString();
                            token.Length = 0;
                            if (expectKey)
                            {
                                key = text;
                                expectKey = false;
                            }
                            else if (vansDepth == 1 && text != "null" && text.Length > 0)
                            {
                                vans.Add(text);
                            }
                            else if (objectDepth == 2 && key == "PathMethode" && text != "null")
                            {
                                methode = text;
                            }
                            continue;
                        }
                        token.Append(ch);
                        continue;
                    }

                    if (inLiteral)
                    {
                        if (IsLiteralChar(ch))
                        {
                            literal.Append(ch);
                            continue;
                        }
                        inLiteral = false;
                    }

                    if (ch == '"')
                    {
                        inString = true;
                        token.Length = 0;
                        continue;
                    }
                    if (ch == '{')
                    {
                        containers.Push(true);
                        objectDepth++;
                        if (objectDepth == 2)
                        {
                            methode = null;
                            vans.Clear();
                            vansDepth = 0;
                        }
                        key = null;
                        expectKey = true;
                        continue;
                    }
                    if (ch == '[')
                    {
                        containers.Push(false);
                        expectKey = false;
                        if (objectDepth == 2 && key == "VANs" && vansDepth == 0)
                        {
                            vansDepth = 1;
                        }
                        else if (vansDepth > 0)
                        {
                            vansDepth++;
                        }
                        continue;
                    }
                    if (ch == '}')
                    {
                        if (objectDepth == 2)
                        {
                            Store(map, methode, vans);
                            vans.Clear();
                            methode = null;
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        if (objectDepth > 0)
                        {
                            objectDepth--;
                        }
                        key = null;
                        expectKey = false;
                        continue;
                    }
                    if (ch == ']')
                    {
                        if (vansDepth > 0)
                        {
                            vansDepth--;
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        continue;
                    }
                    if (ch == ':')
                    {
                        expectKey = false;
                        continue;
                    }
                    if (ch == ',')
                    {
                        expectKey = containers.Count > 0 && containers.Peek();
                        if (vansDepth == 0)
                        {
                            key = null;
                        }
                        continue;
                    }
                }
            }
            return map;
        }

        static void Store(Dictionary<string, string> map, string methode, List<string> vans)
        {
            if (string.IsNullOrEmpty(methode) || vans == null)
            {
                return;
            }
            for (int i = 0; i < vans.Count; i++)
            {
                string van = vans[i];
                if (string.IsNullOrEmpty(van) || map.ContainsKey(van))
                {
                    continue;
                }
                map[van] = methode;
            }
        }

        static bool IsLiteralChar(char ch)
        {
            return char.IsLetterOrDigit(ch) || ch == '+' || ch == '-' || ch == '.';
        }

        static char Unescape(char ch)
        {
            switch (ch)
            {
                case 'b': return '\b';
                case 'f': return '\f';
                case 'n': return '\n';
                case 'r': return '\r';
                case 't': return '\t';
                default: return ch;
            }
        }

        static int Hex(char ch)
        {
            if (ch >= '0' && ch <= '9') return ch - '0';
            if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
            if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
            return 0;
        }
    }
}
'@
}

if (-not ('Nono.PlaniSuiveurIndex' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Nono
{
    public sealed class PlaniPilotageInfo
    {
        public string Suiveur { get; set; }
        public string RaBe { get; set; }
        public string Assistant { get; set; }
        public string EntreeEl { get; set; }
        public string RmElec { get; set; }
        public string Rmv { get; set; }
        public string Van { get; set; }
        public string Modele { get; set; }
    }

    public static class PlaniSuiveurIndex
    {
        public static Dictionary<string, PlaniPilotageInfo> Empty()
        {
            return new Dictionary<string, PlaniPilotageInfo>(StringComparer.OrdinalIgnoreCase);
        }

        public static Dictionary<string, PlaniPilotageInfo> Load(Stream stream)
        {
            Dictionary<string, PlaniPilotageInfo> map = Empty();
            using (var reader = new StreamReader(stream, Encoding.UTF8, true, 65536, true))
            {
                var containers = new Stack<bool>();
                bool inString = false;
                bool escape = false;
                bool expectKey = false;
                bool inLiteral = false;
                int unicodeLeft = 0;
                int unicode = 0;
                int objectDepth = 0;
                var token = new StringBuilder();
                var literal = new StringBuilder();
                string key = null;
                string numero = null;
                string suiveur = null;
                string rabe = null;
                string assistant = null;
                string entree = null;
                string van = null;
                string modele = null;
                string rmelec = null;
                string rmv = null;
                int raw;
                while ((raw = reader.Read()) != -1)
                {
                    char ch = (char)raw;
                    if (inString)
                    {
                        if (unicodeLeft > 0)
                        {
                            unicode = (unicode << 4) + Hex(ch);
                            unicodeLeft--;
                            if (unicodeLeft == 0)
                            {
                                token.Append((char)unicode);
                            }
                            continue;
                        }
                        if (escape)
                        {
                            escape = false;
                            if (ch == 'u')
                            {
                                unicodeLeft = 4;
                                unicode = 0;
                                continue;
                            }
                            token.Append(Unescape(ch));
                            continue;
                        }
                        if (ch == '\\')
                        {
                            escape = true;
                            continue;
                        }
                        if (ch == '"')
                        {
                            inString = false;
                            string text = token.ToString();
                            token.Length = 0;
                            if (expectKey)
                            {
                                key = text;
                                expectKey = false;
                            }
                            else if (objectDepth == 2)
                            {
                                Remember(key, text, ref numero, ref suiveur, ref rabe, ref assistant, ref entree, ref van, ref modele, ref rmelec, ref rmv);
                            }
                            continue;
                        }
                        token.Append(ch);
                        continue;
                    }

                    if (inLiteral)
                    {
                        if (IsLiteralChar(ch))
                        {
                            literal.Append(ch);
                            continue;
                        }
                        if (objectDepth == 2)
                        {
                            Remember(key, literal.ToString(), ref numero, ref suiveur, ref rabe, ref assistant, ref entree, ref van, ref modele, ref rmelec, ref rmv);
                        }
                        inLiteral = false;
                    }

                    if (ch == '"')
                    {
                        inString = true;
                        token.Length = 0;
                        continue;
                    }
                    if (ch == '{')
                    {
                        containers.Push(true);
                        objectDepth++;
                        if (objectDepth == 2)
                        {
                            numero = null;
                            suiveur = null;
                            rabe = null;
                            assistant = null;
                            entree = null;
                            van = null;
                            modele = null;
                            rmelec = null;
                            rmv = null;
                        }
                        key = null;
                        expectKey = true;
                        continue;
                    }
                    if (ch == '[')
                    {
                        containers.Push(false);
                        expectKey = false;
                        continue;
                    }
                    if (ch == '}')
                    {
                        if (objectDepth == 2)
                        {
                            Store(map, numero, suiveur, rabe, assistant, entree, van, modele, rmelec, rmv);
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        if (objectDepth > 0)
                        {
                            objectDepth--;
                        }
                        key = null;
                        expectKey = false;
                        continue;
                    }
                    if (ch == ']')
                    {
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        continue;
                    }
                    if (ch == ':')
                    {
                        expectKey = false;
                        continue;
                    }
                    if (ch == ',')
                    {
                        expectKey = containers.Count > 0 && containers.Peek();
                        key = null;
                        continue;
                    }
                    if (!char.IsWhiteSpace(ch) && objectDepth == 2 && (key == "NumeroCommande" || key == "SuiveurMarche" || key == "RaBe" || key == "AssistantBe" || key == "EntreeEl" || key == "RmElec" || key == "Rmv" || key == "Modele" || key == "VANs"))
                    {
                        inLiteral = true;
                        literal.Length = 0;
                        literal.Append(ch);
                    }
                }
            }
            return map;
        }

        static void Remember(string key, string text, ref string numero, ref string suiveur, ref string rabe, ref string assistant, ref string entree, ref string van, ref string modele, ref string rmelec, ref string rmv)
        {
            if (string.IsNullOrEmpty(text) || text == "null")
            {
                return;
            }
            if (key == "NumeroCommande")
            {
                numero = text;
            }
            else if (key == "SuiveurMarche")
            {
                suiveur = text;
            }
            else if (key == "RaBe")
            {
                rabe = text;
            }
            else if (key == "AssistantBe")
            {
                assistant = text;
            }
            else if (key == "EntreeEl")
            {
                entree = text;
            }
            else if (key == "RmElec")
            {
                rmelec = text;
            }
            else if (key == "Rmv")
            {
                rmv = text;
            }
            else if (key == "Modele")
            {
                modele = text;
            }
            else if (key == "VANs" && string.IsNullOrEmpty(van))
            {
                van = text;
            }
        }

        static void Store(Dictionary<string, PlaniPilotageInfo> map, string numero, string suiveur, string rabe, string assistant, string entree, string van, string modele, string rmelec, string rmv)
        {
            if (string.IsNullOrEmpty(numero) || map.ContainsKey(numero))
            {
                return;
            }
            if (string.IsNullOrEmpty(suiveur) && string.IsNullOrEmpty(rabe) && string.IsNullOrEmpty(assistant) && string.IsNullOrEmpty(entree) && string.IsNullOrEmpty(rmelec) && string.IsNullOrEmpty(rmv))
            {
                return;
            }
            var info = new PlaniPilotageInfo();
            info.Suiveur = suiveur ?? "";
            info.RaBe = rabe ?? "";
            info.Assistant = assistant ?? "";
            info.EntreeEl = entree ?? "";
            info.RmElec = rmelec ?? "";
            info.Rmv = rmv ?? "";
            info.Van = van ?? "";
            info.Modele = modele ?? "";
            map[numero] = info;
        }

        static bool IsLiteralChar(char ch)
        {
            return char.IsLetterOrDigit(ch) || ch == '+' || ch == '-' || ch == '.';
        }

        static char Unescape(char ch)
        {
            switch (ch)
            {
                case 'b': return '\b';
                case 'f': return '\f';
                case 'n': return '\n';
                case 'r': return '\r';
                case 't': return '\t';
                default: return ch;
            }
        }

        static int Hex(char ch)
        {
            if (ch >= '0' && ch <= '9') return ch - '0';
            if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
            if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
            return 0;
        }
    }
}
'@
}

if (-not ('Nono.PlaniResumeIndex' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace Nono
{
    public sealed class PlaniResumeInfo
    {
        public string Numero = "";
        public string Affaire = "";
        public string Client = "";
        public string Vp = "";
        public string Modele = "";
        public string PathCommande = "";
        public string PathMethode = "";
        public string SemainePassage = "";
        public List<string> Vans = new List<string>();
        public List<PlaniPlan> Plans = new List<PlaniPlan>();
    }

    public sealed class PlaniPlan
    {
        public string Ft = "";
        public string Plan = "";
    }

    public static class PlaniResumeIndex
    {
        public static Dictionary<string, PlaniResumeInfo> Empty()
        {
            return new Dictionary<string, PlaniResumeInfo>(StringComparer.OrdinalIgnoreCase);
        }

        public static Dictionary<string, PlaniResumeInfo> Load(Stream stream)
        {
            Dictionary<string, PlaniResumeInfo> map = Empty();
            using (var reader = new StreamReader(stream, Encoding.UTF8, true, 65536, true))
            {
                var containers = new Stack<bool>();
                bool inString = false;
                bool escape = false;
                bool expectKey = false;
                bool inLiteral = false;
                bool inVans = false;
                bool inPlans = false;
                int unicodeLeft = 0;
                int unicode = 0;
                int objectDepth = 0;
                int vanDepth = 0;
                int plansDepth = 0;
                var token = new StringBuilder();
                var literal = new StringBuilder();
                string key = null;
                string numero = null;
                string affaire = null;
                string client = null;
                string vp = null;
                string modele = null;
                string pathCommande = null;
                string pathMethode = null;
                string semaine = null;
                string planFt = null;
                string planNo = null;
                var vans = new List<string>();
                var plans = new List<PlaniPlan>();
                int raw;
                while ((raw = reader.Read()) != -1)
                {
                    char ch = (char)raw;
                    if (inString)
                    {
                        if (unicodeLeft > 0)
                        {
                            unicode = (unicode << 4) + Hex(ch);
                            unicodeLeft--;
                            if (unicodeLeft == 0)
                            {
                                token.Append((char)unicode);
                            }
                            continue;
                        }
                        if (escape)
                        {
                            escape = false;
                            if (ch == 'u')
                            {
                                unicodeLeft = 4;
                                unicode = 0;
                                continue;
                            }
                            token.Append(Unescape(ch));
                            continue;
                        }
                        if (ch == '\\')
                        {
                            escape = true;
                            continue;
                        }
                        if (ch == '"')
                        {
                            inString = false;
                            string text = token.ToString();
                            token.Length = 0;
                            if (expectKey)
                            {
                                key = text;
                                expectKey = false;
                            }
                            else if (inVans)
                            {
                                vans.Add(text);
                            }
                            else if (inPlans)
                            {
                                if (objectDepth == 3)
                                {
                                    RememberPlan(key, text, ref planFt, ref planNo);
                                }
                            }
                            else if (objectDepth == 2)
                            {
                                Remember(key, text, ref numero, ref affaire, ref client, ref vp, ref modele, ref pathCommande, ref pathMethode, ref semaine);
                            }
                            continue;
                        }
                        token.Append(ch);
                        continue;
                    }

                    if (inLiteral)
                    {
                        if (IsLiteralChar(ch))
                        {
                            literal.Append(ch);
                            continue;
                        }
                        if (inVans)
                        {
                            vans.Add(literal.ToString());
                        }
                        else if (inPlans)
                        {
                            if (objectDepth == 3)
                            {
                                RememberPlan(key, literal.ToString(), ref planFt, ref planNo);
                            }
                        }
                        else if (objectDepth == 2)
                        {
                            Remember(key, literal.ToString(), ref numero, ref affaire, ref client, ref vp, ref modele, ref pathCommande, ref pathMethode, ref semaine);
                        }
                        inLiteral = false;
                    }

                    if (ch == '"')
                    {
                        inString = true;
                        token.Length = 0;
                        continue;
                    }
                    if (ch == '{')
                    {
                        containers.Push(true);
                        objectDepth++;
                        if (objectDepth == 2)
                        {
                            numero = null;
                            affaire = null;
                            client = null;
                            vp = null;
                            modele = null;
                            pathCommande = null;
                            pathMethode = null;
                            semaine = null;
                            vans = new List<string>();
                            plans = new List<PlaniPlan>();
                            inPlans = false;
                            plansDepth = 0;
                        }
                        else if (objectDepth == 3 && inPlans)
                        {
                            planFt = null;
                            planNo = null;
                        }
                        key = null;
                        expectKey = true;
                        continue;
                    }
                    if (ch == '[')
                    {
                        if (!inVans && !inPlans && objectDepth == 2 && key == "VANs")
                        {
                            inVans = true;
                            vanDepth = 1;
                        }
                        else if (inVans)
                        {
                            vanDepth++;
                        }
                        else if (!inPlans && objectDepth == 2 && key == "Plans")
                        {
                            inPlans = true;
                            plansDepth = 1;
                        }
                        else if (inPlans)
                        {
                            plansDepth++;
                        }
                        containers.Push(false);
                        expectKey = false;
                        continue;
                    }
                    if (ch == '}')
                    {
                        if (objectDepth == 3 && inPlans)
                        {
                            if (!string.IsNullOrEmpty(planNo))
                            {
                                var plan = new PlaniPlan();
                                plan.Ft = planFt ?? "";
                                plan.Plan = planNo;
                                plans.Add(plan);
                            }
                            planFt = null;
                            planNo = null;
                        }
                        if (objectDepth == 2)
                        {
                            Store(map, numero, affaire, client, vp, modele, pathCommande, pathMethode, semaine, vans, plans);
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        if (objectDepth > 0)
                        {
                            objectDepth--;
                        }
                        key = null;
                        expectKey = false;
                        continue;
                    }
                    if (ch == ']')
                    {
                        if (inVans)
                        {
                            vanDepth--;
                            if (vanDepth <= 0)
                            {
                                inVans = false;
                                vanDepth = 0;
                            }
                        }
                        if (inPlans)
                        {
                            plansDepth--;
                            if (plansDepth <= 0)
                            {
                                inPlans = false;
                                plansDepth = 0;
                            }
                        }
                        if (containers.Count > 0)
                        {
                            containers.Pop();
                        }
                        continue;
                    }
                    if (ch == ':')
                    {
                        expectKey = false;
                        continue;
                    }
                    if (ch == ',')
                    {
                        expectKey = containers.Count > 0 && containers.Peek();
                        key = null;
                        continue;
                    }
                    if (!char.IsWhiteSpace(ch) && (inVans || (inPlans && objectDepth == 3) || (objectDepth == 2 && IsResumeKey(key))))
                    {
                        inLiteral = true;
                        literal.Length = 0;
                        literal.Append(ch);
                    }
                }
            }
            return map;
        }

        static bool IsResumeKey(string key)
        {
            return key == "NumeroCommande" || key == "AffaireDossier" || key == "Client" || key == "PartNbr" || key == "Modele" || key == "PathCommande" || key == "PathMethode" || key == "SemainePassage";
        }

        static void Remember(string key, string text, ref string numero, ref string affaire, ref string client, ref string vp, ref string modele, ref string pathCommande, ref string pathMethode, ref string semaine)
        {
            if (text == "null")
            {
                return;
            }
            if (key == "NumeroCommande") numero = text;
            else if (key == "AffaireDossier") affaire = text;
            else if (key == "Client") client = text;
            else if (key == "PartNbr") vp = text;
            else if (key == "Modele") modele = text;
            else if (key == "PathCommande") pathCommande = text;
            else if (key == "PathMethode") pathMethode = text;
            else if (key == "SemainePassage") semaine = text;
        }

        static void RememberPlan(string key, string text, ref string planFt, ref string planNo)
        {
            if (text == "null")
            {
                return;
            }
            if (key == "Ft") planFt = text;
            else if (key == "Plan") planNo = text;
        }

        static void Store(Dictionary<string, PlaniResumeInfo> map, string numero, string affaire, string client, string vp, string modele, string pathCommande, string pathMethode, string semaine, List<string> vans, List<PlaniPlan> plans)
        {
            if (string.IsNullOrEmpty(numero) || map.ContainsKey(numero))
            {
                return;
            }
            var info = new PlaniResumeInfo();
            info.Numero = numero ?? "";
            info.Affaire = affaire ?? "";
            info.Client = client ?? "";
            info.Vp = vp ?? "";
            info.Modele = modele ?? "";
            info.PathCommande = pathCommande ?? "";
            info.PathMethode = pathMethode ?? "";
            info.SemainePassage = semaine ?? "";
            if (vans != null)
            {
                info.Vans.AddRange(vans);
            }
            if (plans != null)
            {
                info.Plans.AddRange(plans);
            }
            map[numero] = info;
        }

        static bool IsLiteralChar(char ch)
        {
            return char.IsLetterOrDigit(ch) || ch == '+' || ch == '-' || ch == '.';
        }

        static char Unescape(char ch)
        {
            switch (ch)
            {
                case 'b': return '\b';
                case 'f': return '\f';
                case 'n': return '\n';
                case 'r': return '\r';
                case 't': return '\t';
                default: return ch;
            }
        }

        static int Hex(char ch)
        {
            if (ch >= '0' && ch <= '9') return ch - '0';
            if (ch >= 'a' && ch <= 'f') return ch - 'a' + 10;
            if (ch >= 'A' && ch <= 'F') return ch - 'A' + 10;
            return 0;
        }
    }
}
'@
}

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:PlaniLogBox = $null
$script:PlaniCommandesAffichees = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
# Tableaux PowerPoint / Auteur, stockes une seule fois dans la page (identifiant -> tableau) et references par les cellules.
$script:PlaniRapportsGlobaux = @{}
$script:PlaniRunning = $false

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$nonoRoot = Split-Path -Parent $scriptDir
$dataDir = Join-Path $nonoRoot '_DATA'
$configPath = Join-Path $nonoRoot '_CONFIG\plani_prod.ps1'

function Get-PlaniConfigText {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)

    $bytes = [System.IO.File]::ReadAllBytes($LiteralPath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        return [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3)
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        return [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2)
    }

    $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
    try {
        return $utf8Strict.GetString($bytes)
    }
    catch {
        return [System.Text.Encoding]::GetEncoding(1252).GetString($bytes)
    }
}

function Import-PlaniConfig {
    param([Parameter(Mandatory = $true)][string]$LiteralPath)

    if (-not (Test-Path -LiteralPath $LiteralPath -PathType Leaf)) {
        throw "Fichier de configuration introuvable : $LiteralPath"
    }

    $resolved = [System.IO.Path]::GetFullPath($LiteralPath)
    $configDir = [System.IO.Path]::GetDirectoryName($resolved)
    $text = Get-PlaniConfigText -LiteralPath $resolved
    $dirLiteral = $configDir.Replace("'", "''")
    $text = $text.Replace('$PSScriptRoot', "'$dirLiteral'")
    $result = & ([scriptblock]::Create($text))
    if ($result -isnot [hashtable]) {
        throw "La configuration n'a pas renvoye de table : $resolved"
    }
    return $result
}

function Resolve-PlaniOutputFile {
    param(
        $Config,
        [Parameter(Mandatory = $true)][string]$NonoRoot
    )

    $output = ''
    if ($null -ne $Config -and $Config.ContainsKey('OutputPath') -and $null -ne $Config.OutputPath) {
        $output = [string]$Config.OutputPath
    }
    $output = $output.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($output)) {
        throw 'OutputPath est vide dans _CONFIG\plani_prod.ps1'
    }
    # Un chemin absolu (lecteur, UNC) est conserve tel quel, y compris hors de Nono_bleu.
    # Seul un chemin relatif est complete a partir de la racine du projet.
    if (-not [System.IO.Path]::IsPathRooted($output)) {
        $output = Join-Path $NonoRoot $output
    }
    $output = [System.IO.Path]::GetFullPath($output)
    if ($output.EndsWith('.html', [System.StringComparison]::OrdinalIgnoreCase)) {
        return $output
    }
    return (Join-Path $output 'Plani_prod.html')
}

function Resolve-PlaniPlansDir {
    # Dossier des plans (fichiers <n° de plan>.tif) ; vide si PlansDir n'est pas renseigné : les n° de plan restent alors sans lien.
    param(
        $Config,
        [Parameter(Mandatory = $true)][string]$NonoRoot
    )

    $dir = ''
    if ($null -ne $Config -and $Config.ContainsKey('PlansDir') -and $null -ne $Config.PlansDir) {
        $dir = ([string]$Config.PlansDir).Trim().Trim('"')
    }
    if ([string]::IsNullOrWhiteSpace($dir)) {
        return ''
    }
    if (-not [System.IO.Path]::IsPathRooted($dir)) {
        $dir = Join-Path $NonoRoot $dir
    }
    return [System.IO.Path]::GetFullPath($dir)
}

function Resolve-PlaniDemandePlansDir {
    # Dossier où est déposé le fichier texte "Demande de plans" ; vide si DemandePlansDir n'est pas renseigné : aucun fichier écrit.
    param(
        $Config,
        [Parameter(Mandatory = $true)][string]$NonoRoot
    )

    $dir = ''
    if ($null -ne $Config -and $Config.ContainsKey('DemandePlansDir') -and $null -ne $Config.DemandePlansDir) {
        $dir = ([string]$Config.DemandePlansDir).Trim().Trim('"')
    }
    if ([string]::IsNullOrWhiteSpace($dir)) {
        return ''
    }
    if (-not [System.IO.Path]::IsPathRooted($dir)) {
        $dir = Join-Path $NonoRoot $dir
    }
    return [System.IO.Path]::GetFullPath($dir)
}

function Add-PlaniCommandesAffichees {
    # Mémorise les commandes présentes dans les tableaux de la page (cellule Commande, plusieurs n° séparés par des virgules).
    param([AllowNull()][string]$Numero)

    foreach ($bit in ([string]$Numero).Split(',')) {
        $key = ConvertTo-PlaniCommandeKey $bit
        if (-not [string]::IsNullOrWhiteSpace($key)) {
            [void]$script:PlaniCommandesAffichees.Add($key)
        }
    }
}

function Get-PlaniPlanNumbers {
    # N° de plan (sans doublon, triés) des seules commandes affichées dans la page Plani_prod.
    param(
        $Index,
        $Commandes
    )

    $seen = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    $plans = New-Object System.Collections.Generic.List[string]
    if ($null -ne $Index -and $null -ne $Commandes) {
        foreach ($key in @($Index.Keys)) {
            $item = $Index[$key]
            if ($null -eq $item) { continue }
            $lookup = ConvertTo-PlaniCommandeKey ([string]$item.Numero)
            if ([string]::IsNullOrWhiteSpace($lookup)) { $lookup = ConvertTo-PlaniCommandeKey ([string]$key) }
            if ([string]::IsNullOrWhiteSpace($lookup) -or -not $Commandes.Contains($lookup)) { continue }
            foreach ($plan in @($item.Plans)) {
                if ($null -eq $plan) { continue }
                $number = ([string]$plan.Plan).Trim()
                if ([string]::IsNullOrWhiteSpace($number)) { continue }
                if ($seen.Add($number)) { [void]$plans.Add($number) }
            }
        }
    }
    $array = $plans.ToArray()
    [Array]::Sort($array, [System.StringComparer]::OrdinalIgnoreCase)
    return , $array
}
function Write-PlaniDemandePlans {
    # Écrit <aaaa-mm-jj_hh-mm-ss>.txt (un n° de plan par ligne) dans le dossier de demande. Retourne le chemin, ou '' si rien n'est écrit.
    param(
        [string]$Dir,
        [string[]]$Plans,
        [datetime]$Now
    )

    if ([string]::IsNullOrWhiteSpace($Dir) -or $null -eq $Plans -or $Plans.Count -eq 0) {
        return ''
    }
    [void][System.IO.Directory]::CreateDirectory($Dir)
    $file = Join-Path $Dir ($Now.ToString('yyyy-MM-dd_HH-mm-ss') + '.txt')
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($file, (($Plans -join "`r`n") + "`r`n"), $utf8)
    return $file
}

function Resolve-PlaniTractionDir {
    param(
        $Config,
        [Parameter(Mandatory = $true)][string]$NonoRoot
    )

    $dir = ''
    if ($null -ne $Config -and $Config.ContainsKey('TractionDir') -and $null -ne $Config.TractionDir) {
        $dir = [string]$Config.TractionDir
    }
    $dir = $dir.Trim().Trim('"')
    if ([string]::IsNullOrWhiteSpace($dir)) {
        throw 'TractionDir est vide dans _CONFIG\plani_prod.ps1'
    }
    if (-not [System.IO.Path]::IsPathRooted($dir)) {
        $dir = Join-Path $NonoRoot $dir
    }
    $dir = [System.IO.Path]::GetFullPath($dir)
    if (-not (Test-Path -LiteralPath $dir -PathType Container)) {
        throw "Dossier Traction introuvable : $dir"
    }
    return $dir
}

function Get-PlaniTractionSources {
    param([Parameter(Mandatory = $true)][string]$Directory)

    $suffixes = @('EG0', 'EL0', 'NG0')
    $names = @([System.IO.Directory]::GetFiles($Directory, '*.xlsm'))
    $sources = New-Object System.Collections.Generic.List[object]
    foreach ($suffix in $suffixes) {
        $match = $null
        foreach ($name in $names) {
            $base = [System.IO.Path]::GetFileNameWithoutExtension($name)
            if ($base.EndsWith($suffix, [System.StringComparison]::OrdinalIgnoreCase)) {
                $match = $name
                break
            }
        }
        if ([string]::IsNullOrWhiteSpace($match)) {
            continue
        }
        [void]$sources.Add([pscustomobject]@{
            Suffix = $suffix
            Path = $match
            CsvName = ('Traction ' + $suffix + '.csv')
        })
    }
    if ($sources.Count -eq 0) {
        throw "Aucun classeur Traction ligne EG0, EL0 ou NG0 dans $Directory"
    }
    return @($sources.ToArray())
}

function Get-PlaniColumnIndex {
    param([string]$CellRef)
    $letters = ($CellRef -replace '\d', '')
    $index = 0
    foreach ($char in $letters.ToCharArray()) {
        $index = ($index * 26) + ([int][char]$char - 64)
    }
    return $index
}

function Get-PlaniSharedStrings {
    param($Zip)
    $entry = $Zip.GetEntry('xl/sharedStrings.xml')
    $strings = New-Object System.Collections.Generic.List[string]
    if ($null -eq $entry) {
        return $strings
    }
    $doc = New-Object System.Xml.XmlDocument
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try { $doc.LoadXml($reader.ReadToEnd()) }
    finally { $reader.Dispose() }
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    foreach ($item in $doc.SelectNodes('//m:si', $ns)) {
        $parts = @($item.SelectNodes('.//m:t', $ns) | ForEach-Object { $_.'#text' })
        [void]$strings.Add(($parts -join ''))
    }
    return $strings
}

function Get-PlaniSheetEntryName {
    param($Zip)
    $workbookEntry = $Zip.GetEntry('xl/workbook.xml')
    $relsEntry = $Zip.GetEntry('xl/_rels/workbook.xml.rels')
    if ($null -eq $workbookEntry -or $null -eq $relsEntry) {
        throw 'Classeur Traction illisible.'
    }
    $workbook = New-Object System.Xml.XmlDocument
    $rels = New-Object System.Xml.XmlDocument
    $reader = New-Object System.IO.StreamReader($workbookEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $workbook.LoadXml($reader.ReadToEnd()) } finally { $reader.Dispose() }
    $reader = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $rels.LoadXml($reader.ReadToEnd()) } finally { $reader.Dispose() }

    $ns = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
    $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $sheet = $workbook.SelectSingleNode('//m:sheet[@name="Position VI"]', $ns)
    if ($null -eq $sheet) {
        throw 'Onglet "Position VI" introuvable dans le classeur Traction.'
    }
    $relId = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $relNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
    $relNs.AddNamespace('pr', 'http://schemas.openxmlformats.org/package/2006/relationships')
    $rel = $rels.SelectSingleNode("//pr:Relationship[@Id='$relId']", $relNs)
    if ($null -eq $rel) {
        throw 'Feuille Position VI introuvable dans le classeur.'
    }
    $target = [string]$rel.GetAttribute('Target')
    $target = $target.Replace('\', '/').TrimStart('/')
    if ($target.StartsWith('xl/')) {
        return $target
    }
    return ('xl/' + $target)
}

function ConvertTo-PlaniExcelDate {
    param([string]$NumberText)
    $number = 0.0
    if (-not [double]::TryParse($NumberText, [System.Globalization.NumberStyles]::Float, [cultureinfo]::InvariantCulture, [ref]$number)) {
        return $null
    }
    if ($number -lt 1 -or $number -gt 80000) {
        return $null
    }
    return [datetime]::FromOADate($number)
}

function Get-PlaniTractionDateWindow {
    # Dates retenues : la date du jour (si presente), les deux premieres dates suivantes
    # et la premiere date precedente (si elle existe), parmi les dates reellement presentes.
    param(
        [AllowNull()][datetime[]]$Dates,
        [datetime]$Today = ([datetime]::Today)
    )
    $day = $Today.Date
    $distinct = @(@($Dates) | Where-Object { $null -ne $_ } | ForEach-Object { $_.Date } | Sort-Object -Unique)
    $window = New-Object System.Collections.Generic.List[datetime]
    $before = @($distinct | Where-Object { $_ -lt $day })
    if ($before.Count -gt 0) {
        [void]$window.Add([datetime]$before[$before.Count - 1])
    }
    if ($distinct -contains $day) {
        [void]$window.Add($day)
    }
    $after = @($distinct | Where-Object { $_ -gt $day })
    for ($i = 0; $i -lt [Math]::Min(2, $after.Count); $i++) {
        [void]$window.Add([datetime]$after[$i])
    }
    return @($window.ToArray())
}

function ConvertFrom-PlaniCellDate {
    param([AllowNull()][string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) {
        return $null
    }
    $parsed = [datetime]::MinValue
    $formats = @('yyyy-MM-dd HH:mm', 'yyyy-MM-dd HH:mm:ss', 'dd/MM/yyyy HH:mm', 'dd/MM/yyyy HH:mm:ss')
    $parsedOk = [datetime]::TryParseExact($Text, $formats, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
    if (-not $parsedOk) {
        $fr = [cultureinfo]::GetCultureInfo('fr-FR')
        $parsedOk = [datetime]::TryParse($Text, $fr, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
    }
    if (-not $parsedOk) {
        return $null
    }
    return $parsed
}

function Get-PlaniTractionRowsDates {
    # Fenetre de dates deduite des lignes deja retenues (en-tete en premiere ligne).
    param(
        $Rows,
        [datetime]$Day = ([datetime]::Today)
    )
    $all = New-Object System.Collections.Generic.List[datetime]
    $index = 0
    foreach ($row in @($Rows)) {
        if ($index -gt 0) {
            $cells = @($row)
            for ($c = 3; $c -lt [Math]::Min(16, $cells.Count); $c++) {
                $parsed = ConvertFrom-PlaniCellDate -Text ([string]$cells[$c])
                if ($null -ne $parsed) {
                    [void]$all.Add($parsed.Date)
                }
            }
        }
        $index++
    }
    return @(Get-PlaniTractionDateWindow -Dates $all.ToArray() -Today $Day)
}

function Get-PlaniPositionViRows {
    param(
        [Parameter(Mandatory = $true)][string]$WorkbookPath,
        [datetime]$Today = ([datetime]::Today)
    )

    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('plani_traction_' + [guid]::NewGuid().ToString('n') + '.xlsm')
    $inputStream = [System.IO.File]::Open($WorkbookPath, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $outputStream = [System.IO.File]::Create($temp)
        try { $inputStream.CopyTo($outputStream) }
        finally { $outputStream.Dispose() }
    }
    finally { $inputStream.Dispose() }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($temp)
    try {
        $shared = Get-PlaniSharedStrings -Zip $zip
        $sheetName = Get-PlaniSheetEntryName -Zip $zip
        $sheetEntry = $zip.GetEntry($sheetName)
        if ($null -eq $sheetEntry) {
            throw "Feuille introuvable : $sheetName"
        }
        $doc = New-Object System.Xml.XmlDocument
        $reader = New-Object System.IO.StreamReader($sheetEntry.Open(), [System.Text.Encoding]::UTF8)
        try { $doc.LoadXml($reader.ReadToEnd()) }
        finally { $reader.Dispose() }
    }
    finally {
        $zip.Dispose()
        Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }

    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $table = New-Object System.Collections.Generic.List[object]
    $candidates = New-Object System.Collections.Generic.List[object]
    $allDates = New-Object System.Collections.Generic.List[datetime]
    $isHeader = $true
    foreach ($rowNode in $doc.SelectNodes('//m:sheetData/m:row', $ns)) {
        $cells = New-Object string[] 16
        $rowDates = New-Object System.Collections.Generic.List[datetime]
        foreach ($cell in $rowNode.SelectNodes('m:c', $ns)) {
            $column = Get-PlaniColumnIndex -CellRef ([string]$cell.GetAttribute('r'))
            if ($column -lt 1 -or $column -gt 16) {
                continue
            }
            $type = [string]$cell.GetAttribute('t')
            $valueNode = $cell.SelectSingleNode('m:v', $ns)
            $raw = ''
            if ($null -ne $valueNode) {
                $raw = [string]$valueNode.InnerText
            }
            $text = $raw
            $asDate = $null
            if ($type -eq 's') {
                $index = 0
                if ([int]::TryParse($raw, [ref]$index) -and $index -ge 0 -and $index -lt $shared.Count) {
                    $text = [string]$shared[$index]
                }
            }
            elseif ($type -eq 'inlineStr') {
                $text = [string]$cell.SelectSingleNode('m:is', $ns).InnerText
            }
            elseif ($column -ge 4) {
                $asDate = ConvertTo-PlaniExcelDate -NumberText $raw
                if ($null -ne $asDate) {
                    $text = $asDate.ToString('yyyy-MM-dd HH:mm')
                    [void]$rowDates.Add($asDate.Date)
                    [void]$allDates.Add($asDate.Date)
                }
            }
            $cells[$column - 1] = $text
        }
        if ($isHeader) {
            for ($i = 0; $i -lt 16; $i++) {
                if ([string]::IsNullOrWhiteSpace($cells[$i])) {
                    $cells[$i] = 'Col' + ($i + 1)
                }
            }
            [void]$table.Add($cells)
            $isHeader = $false
            continue
        }
        $hasValue = @($cells | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }).Count -gt 0
        if ($hasValue -and $rowDates.Count -gt 0) {
            [void]$candidates.Add([pscustomobject]@{ Cells = $cells; Dates = $rowDates.ToArray() })
        }
    }
    # Criteres : date du jour, deux premieres dates suivantes, premiere date precedente (les dates ont des creux)
    $window = @(Get-PlaniTractionDateWindow -Dates $allDates.ToArray() -Today $Today)
    foreach ($candidate in $candidates) {
        $hit = $false
        foreach ($d in $candidate.Dates) {
            if ($window -contains $d) {
                $hit = $true
                break
            }
        }
        if ($hit) {
            [void]$table.Add($candidate.Cells)
        }
    }
    return @($table.ToArray())
}

function ConvertTo-PlaniCsvField {
    param([AllowNull()][string]$Value)
    if ($null -eq $Value) {
        return ''
    }
    if ($Value.IndexOfAny([char[]]@(';', '"', "`r", "`n")) -ge 0) {
        return '"' + $Value.Replace('"', '""') + '"'
    }
    return $Value
}

function Export-PlaniTractionCsv {
    param(
        [Parameter(Mandatory = $true)][string]$CsvPath,
        [Parameter(Mandatory = $true)][object[]]$Rows
    )
    $lines = New-Object System.Collections.Generic.List[string]
    foreach ($row in $Rows) {
        $fields = foreach ($cell in @($row)) {
            ConvertTo-PlaniCsvField -Value ([string]$cell)
        }
        [void]$lines.Add(($fields -join ';'))
    }
    $utf8 = New-Object System.Text.UTF8Encoding $true
    [System.IO.File]::WriteAllLines($CsvPath, $lines.ToArray(), $utf8)
}

function ConvertTo-PlaniHtmlText {
    param([AllowNull()][string]$Value)
    if ([string]::IsNullOrEmpty($Value)) {
        return ''
    }
    return [System.Net.WebUtility]::HtmlEncode($Value)
}

function Get-PlaniCommandeIndex {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $zipPath = Join-Path $DataDir 'commandes-db.zip'
    if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        Write-Output -NoEnumerate ([Nono.PlaniCommandeIndex]::Empty())
        return
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $entry = $zip.GetEntry('commandes-db.json')
        if ($null -eq $entry) {
            Write-Output -NoEnumerate ([Nono.PlaniCommandeIndex]::Empty())
            return
        }
        $stream = $entry.Open()
        try {
            $index = [Nono.PlaniCommandeIndex]::Load($stream)
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }

    Write-Output -NoEnumerate $index
}

function Get-PlaniSuiveurIndex {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $zipPath = Join-Path $DataDir 'commandes-db.zip'
    if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        Write-Output -NoEnumerate ([Nono.PlaniSuiveurIndex]::Empty())
        return
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $entry = $zip.GetEntry('commandes-db.json')
        if ($null -eq $entry) {
            Write-Output -NoEnumerate ([Nono.PlaniSuiveurIndex]::Empty())
            return
        }
        $stream = $entry.Open()
        try {
            $index = [Nono.PlaniSuiveurIndex]::Load($stream)
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }

    Write-Output -NoEnumerate $index
}

function Get-PlaniResumeIndex {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $zipPath = Join-Path $DataDir 'commandes-db.zip'
    if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        Write-Output -NoEnumerate ([Nono.PlaniResumeIndex]::Empty())
        return
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $entry = $zip.GetEntry('commandes-db.json')
        if ($null -eq $entry) {
            Write-Output -NoEnumerate ([Nono.PlaniResumeIndex]::Empty())
            return
        }
        $stream = $entry.Open()
        try {
            $index = [Nono.PlaniResumeIndex]::Load($stream)
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }

    Write-Output -NoEnumerate $index
}

function Get-PlaniModeles {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $path = Join-Path $DataDir 'modele.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return @()
    }
    $parsed = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($null -eq $parsed -or $null -eq $parsed.Modeles) {
        return @()
    }
    return @($parsed.Modeles | Sort-Object { ([string]$_.Vcb).Length } -Descending)
}

function Resolve-PlaniModele {
    param(
        [AllowNull()][string]$Vp,
        [object[]]$Modeles
    )
    $vp = [string]$Vp
    if ([string]::IsNullOrWhiteSpace($vp)) {
        return ''
    }
    if ($vp.Length -lt 8) {
        return ''
    }
    $code = $vp.Substring(0, 8)
    foreach ($modele in @($Modeles)) {
        if ([string]::Equals([string]$modele.Vcb, $code, [System.StringComparison]::OrdinalIgnoreCase)) {
            return [string]$modele.Modele
        }
    }
    return ''
}

function Resolve-PlaniHeure {
    param(
        [AllowNull()][string]$Value,
        [datetime]$Day = ([datetime]::Today),
        [AllowNull()][datetime[]]$Dates = $null
    )
    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) {
        return $null
    }
    $parsed = [datetime]::MinValue
    $formats = @('yyyy-MM-dd HH:mm', 'yyyy-MM-dd HH:mm:ss', 'dd/MM/yyyy HH:mm', 'dd/MM/yyyy HH:mm:ss')
    $parsedOk = [datetime]::TryParseExact($text, $formats, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
    if (-not $parsedOk) {
        $fr = [cultureinfo]::GetCultureInfo('fr-FR')
        $parsedOk = [datetime]::TryParse($text, $fr, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
    }
    if (-not $parsedOk) {
        return $null
    }
    if ($null -ne $Dates) {
        if (@($Dates) -notcontains $parsed.Date) {
            return $null
        }
        $veille = $parsed.Date -lt $Day.Date
        $jour = $parsed.Date -eq $Day.Date
        $suivant = $parsed.Date -gt $Day.Date
    }
    else {
        $veille = $parsed.Date -eq $Day.Date.AddDays(-1)
        $jour = $parsed.Date -eq $Day.Date
        $suivant = $parsed.Date -eq $Day.Date.AddDays(1) -or $parsed.Date -eq $Day.Date.AddDays(2) -or $parsed.Date -eq $Day.Date.AddDays(3)
    }
    if (-not $veille -and -not $jour -and -not $suivant) {
        return $null
    }
    return [pscustomobject]@{
        Heure   = $parsed.ToString('HH:mm')
        Date    = $parsed.Date
        Veille  = $veille
        Suivant = $suivant
    }
}

function Get-PlaniPosteNoms {
    param([AllowNull()][string]$Name)

    $names = New-Object System.Collections.Generic.List[string]
    $text = ([string]$Name).Trim()
    if ([string]::IsNullOrWhiteSpace($text)) {
        return @($names.ToArray())
    }
    [void]$names.Add($text)
    if ($text -match '(?i)^pospe\s*(\d+)$') {
        [void]$names.Add('Poste ' + $Matches[1])
    }
    if ($text -match '(?i)poste\s*(\d+)\s*(?:à|a)\s*(\d+)') {
        $start = [int]$Matches[1]
        $end = [int]$Matches[2]
        if ($start -gt $end) {
            $swap = $start
            $start = $end
            $end = $swap
        }
        for ($i = $start; $i -le $end; $i++) {
            [void]$names.Add('Poste ' + $i)
        }
    }
    return @($names.ToArray())
}

function Get-PlaniPathPosteMap {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $map = @{}
    $path = Join-Path $DataDir 'postes.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $map
    }
    $parsed = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($null -eq $parsed -or $null -eq $parsed.Postes) {
        return $map
    }
    foreach ($poste in @($parsed.Postes)) {
        $line = ''
        $name = ''
        $relative = ''
        if ($null -ne $poste.PSObject.Properties['Ligne']) { $line = ([string]$poste.Ligne).Trim() }
        if ($null -ne $poste.PSObject.Properties['Poste']) { $name = ([string]$poste.Poste).Trim() }
        if ($null -ne $poste.PSObject.Properties['Path']) { $relative = ([string]$poste.Path).Replace('/', '\').Trim().Trim('\') }
        if ([string]::IsNullOrWhiteSpace($line) -or [string]::IsNullOrWhiteSpace($relative)) {
            continue
        }
        if (-not $map.ContainsKey($line)) {
            $map[$line] = @{}
        }
        foreach ($alias in @(Get-PlaniPosteNoms -Name $name)) {
            $key = $alias.Trim().ToLowerInvariant()
            if ([string]::IsNullOrWhiteSpace($key)) {
                continue
            }
            $paths = New-Object System.Collections.Generic.List[string]
            if ($map[$line].ContainsKey($key)) {
                foreach ($known in @($map[$line][$key])) {
                    if (-not [string]::IsNullOrWhiteSpace([string]$known)) {
                        [void]$paths.Add([string]$known)
                    }
                }
            }
            $already = $false
            foreach ($known in $paths) {
                if ($known.Equals($relative, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $already = $true
                    break
                }
            }
            if (-not $already) {
                [void]$paths.Add($relative)
            }
            $map[$line][$key] = @($paths.ToArray())
        }
    }
    return $map
}

function Get-PlaniVanMethode {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $zipPath = Join-Path $DataDir 'commandes-db.zip'
    if (-not (Test-Path -LiteralPath $zipPath -PathType Leaf)) {
        Write-Output -NoEnumerate ([Nono.PlaniMethodeIndex]::Empty())
        return
    }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($zipPath)
    try {
        $entry = $zip.GetEntry('commandes-db.json')
        if ($null -eq $entry) {
            Write-Output -NoEnumerate ([Nono.PlaniMethodeIndex]::Empty())
            return
        }
        $stream = $entry.Open()
        try {
            $index = [Nono.PlaniMethodeIndex]::Load($stream)
        }
        finally {
            $stream.Dispose()
        }
    }
    finally {
        $zip.Dispose()
    }

    Write-Output -NoEnumerate $index
}

function Get-PlaniNomsPa {
    param([Parameter(Mandatory = $true)][string]$DataDir)

    $noms = @{}
    $path = Join-Path $DataDir 'Auteurs.csv'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
        return $noms
    }
    $stream = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::UTF8, $true)
    try {
        $text = $reader.ReadToEnd()
    }
    finally {
        $reader.Dispose()
    }
    if ($text.Length -gt 0 -and [int]$text[0] -eq 0xFEFF) {
        $text = $text.Substring(1)
    }
    $first = $true
    foreach ($line in ($text -split "`r?`n")) {
        if ([string]::IsNullOrWhiteSpace($line)) {
            continue
        }
        if ($first) {
            $first = $false
            continue
        }
        $parts = $line.Split(';')
        if ($parts.Length -lt 2) {
            continue
        }
        $pa = $parts[0].Trim()
        $nom = $parts[1].Trim()
        if ([string]::IsNullOrWhiteSpace($pa) -or [string]::IsNullOrWhiteSpace($nom)) {
            continue
        }
        if (-not $noms.ContainsKey($pa)) {
            $noms[$pa] = $nom
        }
    }
    return $noms
}

function Get-PlaniVanBase {
    param([AllowNull()][string]$Van)
    $van = ([string]$Van).Trim()
    if ($van.Length -gt 8) {
        return $van.Substring(0, 8)
    }
    return $van
}

function Resolve-PlaniMethodeVan {
    param(
        [AllowNull()][string]$Van,
        $VanMethode
    )
    if ($null -eq $VanMethode -or [string]::IsNullOrWhiteSpace($Van)) {
        return ''
    }
    $van = Get-PlaniVanBase -Van $Van
    if ([string]::IsNullOrWhiteSpace($van) -or -not $VanMethode.ContainsKey($van)) {
        return ''
    }
    return [string]$VanMethode[$van]
}

function Get-PlaniDossierPoste {
    param(
        [AllowNull()][string]$Methode,
        [AllowNull()][string]$RelativePath
    )
    if ([string]::IsNullOrWhiteSpace($Methode) -or [string]::IsNullOrWhiteSpace($RelativePath)) {
        return ''
    }
    $root = $Methode.TrimEnd('\')
    if (-not $root.EndsWith('01-Dossiers ligne EL-EG', [System.StringComparison]::OrdinalIgnoreCase)) {
        $root = Join-Path $root '01-Dossiers ligne EL-EG'
    }
    return Join-Path $root ($RelativePath.TrimStart('\'))
}

function Get-PlaniFichiersPptx {
    param(
        [Parameter(Mandatory = $true)][string]$Folder,
        $Noms,
        $Cache
    )
    $cacheKey = $Folder.ToLowerInvariant()
    if ($null -ne $Cache -and $Cache.ContainsKey($cacheKey)) {
        return $Cache[$cacheKey]
    }
    $files = New-Object System.Collections.Generic.List[object]
    if (Test-Path -LiteralPath $Folder -PathType Container) {
        foreach ($file in @([System.IO.Directory]::GetFiles($Folder, '*.pptx'))) {
            $pa = ''
            try {
                $owner = [string](Get-Acl -LiteralPath $file).Owner
                if ($owner -match '\\([^\\]+)$') {
                    $pa = $Matches[1]
                }
                else {
                    $pa = $owner
                }
            }
            catch {
                continue
            }
            $pa = $pa.Trim()
            if ([string]::IsNullOrWhiteSpace($pa)) {
                continue
            }
            $nom = $pa
            if ($null -ne $Noms -and $Noms.ContainsKey($pa)) {
                $nom = [string]$Noms[$pa]
            }
            $dateModif = ''
            try { $dateModif = [System.IO.File]::GetLastWriteTime($file).ToString('dd/MM/yyyy HH:mm') } catch { }
            [void]$files.Add([pscustomobject]@{
                Nom = [System.IO.Path]::GetFileName($file)
                Auteur = $nom
                Date = $dateModif
                Chemin = $file
            })
        }
    }
    $result = $files.ToArray()
    if ($null -ne $Cache) {
        $Cache[$cacheKey] = $files
    }
    return $files
}

function Write-PlaniLog {
    param(
        [AllowEmptyString()][string]$Text = '',
        [string]$ColorName = 'Black'
    )

    $box = $script:PlaniLogBox
    if ($null -eq $box) {
        $consoleColor = [System.ConsoleColor]::Gray
        switch ($ColorName) {
            'Red' { $consoleColor = [System.ConsoleColor]::Red }
            'Green' { $consoleColor = [System.ConsoleColor]::Green }
            'Gold' { $consoleColor = [System.ConsoleColor]::Yellow }
            'Blue' { $consoleColor = [System.ConsoleColor]::Cyan }
        }
        Write-Host $Text -ForegroundColor $consoleColor
        return
    }
    if ($box.IsDisposed) {
        return
    }

    $color = [System.Drawing.Color]::Black
    switch ($ColorName) {
        'Red' { $color = [System.Drawing.Color]::Firebrick }
        'Green' { $color = [System.Drawing.Color]::DarkGreen }
        'Gold' { $color = [System.Drawing.Color]::DarkGoldenrod }
        'Blue' { $color = [System.Drawing.Color]::DarkSlateGray }
    }

    try {
        $box.SelectionStart = $box.TextLength
        $box.SelectionLength = 0
        $box.SelectionColor = $color
        $box.AppendText($Text + "`r`n")
        $box.SelectionColor = $box.ForeColor
        $box.ScrollToCaret()
    }
    catch { }
    Clear-PlaniPendingUiError
}

function Clear-PlaniPendingUiError {
    if ($null -eq $script:PlaniLogBox) { return }
    for ($n = 0; $n -lt 6; $n++) {
        try { [System.Windows.Forms.Application]::DoEvents() } catch { }
    }
}

function New-PlaniCachePptx {
    # Cache partage pour toute la generation : dossiers deja lus (Dossiers) et tableaux SOP deja construits (Tableaux).
    return @{ Dossiers = @{}; Tableaux = @{} }
}

function Get-PlaniTableauPoste {
    # Tableau SOP d'un poste (dossiers, fichiers pptx, auteur, date de modification) pour la commande dont le dossier methode est $Methode.
    # Lecture unique : le resultat est memorise sous la cle dossier methode + dossiers du poste. Retourne $null s'il n'y a aucun pptx.
    param(
        [Parameter(Mandatory = $true)][string]$Methode,
        $Relatives,
        $Noms,
        [Parameter(Mandatory = $true)]$CachePartage,
        [switch]$Detail
    )

    $listeRelatives = @($Relatives)
    $cleTableau = $Methode.TrimEnd('\').ToLowerInvariant() + '|' + (($listeRelatives | ForEach-Object { ([string]$_).ToLowerInvariant() }) -join ';')
    $tableaux = $CachePartage['Tableaux']
    $cache = $CachePartage['Dossiers']
    if ($tableaux.ContainsKey($cleTableau)) {
        $dejaLu = $tableaux[$cleTableau]
        if ($Detail) {
            if ($null -ne $dejaLu) {
                Write-PlaniLog -Text ('    liste deja lue pour cette commande, auteurs : ' + [string]$dejaLu['auteurs']) -ColorName 'Green'
            }
            else {
                Write-PlaniLog -Text '    liste deja lue pour cette commande : aucun pptx' -ColorName 'Gold'
            }
        }
        return $dejaLu
    }
    $names = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    $dossiers = New-Object System.Collections.Generic.List[object]
    foreach ($relative in $listeRelatives) {
        $folder = Get-PlaniDossierPoste -Methode $Methode -RelativePath ([string]$relative)
        if ([string]::IsNullOrWhiteSpace($folder)) {
            continue
        }
        if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
            if ($Detail) { Write-PlaniLog -Text ('    dossier introuvable : ' + $folder) -ColorName 'Gold' }
            continue
        }
        if ($Detail) { Write-PlaniLog -Text ('    ' + $folder) }
        $fichierObjs = New-Object System.Collections.Generic.List[object]
        foreach ($fichier in (Get-PlaniFichiersPptx -Folder $folder -Noms $Noms -Cache $cache)) {
            if ($null -eq $fichier -or [string]::IsNullOrWhiteSpace([string]$fichier.Nom)) {
                continue
            }
            $nom = [string]$fichier.Auteur
            [void]$fichierObjs.Add(@{ nom = [string]$fichier.Nom; auteur = $nom; date = [string]$fichier.Date; chemin = [string]$fichier.Chemin })
            if (-not [string]::IsNullOrWhiteSpace($nom) -and -not $seen.ContainsKey($nom)) {
                $seen[$nom] = $true
                [void]$names.Add($nom)
            }
            if ($Detail) { Write-PlaniLog -Text ('      ' + [string]$fichier.Nom + '  -  ' + $nom) }
        }
        if ($fichierObjs.Count -eq 0 -and $Detail) {
            Write-PlaniLog -Text '      aucun pptx' -ColorName 'Gold'
        }
        if ($fichierObjs.Count -gt 0) {
            [void]$dossiers.Add(@{ dossier = $folder; fichiers = $fichierObjs.ToArray() })
        }
    }
    if ($names.Count -gt 0) {
        if ($Detail) { Write-PlaniLog -Text ('    auteurs : ' + ($names -join ', ')) -ColorName 'Green' }
        $rapportNouveau = @{
            id = 'p' + ($tableaux.Count + 1)
            auteurs = ($names -join ', ')
            dossiers = $dossiers.ToArray()
        }
        $tableaux[$cleTableau] = $rapportNouveau
        return $rapportNouveau
    }
    $tableaux[$cleTableau] = $null
    return $null
}

function Get-PlaniSopPeriode {
    # Periode (Entree EL) des commandes de Pilot dont les SOP sont relevees : de J - SopDepuisJ a J + SopJusquaJ (_CONFIG\plani_prod.ps1).
    param($Config)

    $depuis = 7
    $jusqua = 14
    if ($null -ne $Config -and $Config -is [hashtable]) {
        $valeur = 0
        if ($Config.ContainsKey('SopDepuisJ') -and [int]::TryParse(([string]$Config['SopDepuisJ']).Trim(), [ref]$valeur)) { $depuis = $valeur }
        if ($Config.ContainsKey('SopJusquaJ') -and [int]::TryParse(([string]$Config['SopJusquaJ']).Trim(), [ref]$valeur)) { $jusqua = $valeur }
    }
    $depuis = [Math]::Max(0, [Math]::Min(3650, $depuis))
    $jusqua = [Math]::Max(0, [Math]::Min(3650, $jusqua))
    return [pscustomobject]@{ Depuis = $depuis; Jusqua = $jusqua }
}

function Get-PlaniVue3D {
    # Vue 3D du bus dans l'onglet Pilot et les onglets de ligne (case "3D" de Maj_Plani) : Vue3D dans _CONFIG\plani_prod.ps1, desactivee par defaut.
    param($Config)

    if ($null -eq $Config -or $Config -isnot [hashtable] -or -not $Config.ContainsKey('Vue3D')) { return $false }
    $valeur = $Config['Vue3D']
    if ($valeur -is [bool]) { return $valeur }
    return (@('1', 'true', 'vrai', 'oui', '$true') -contains ([string]$valeur).Trim().ToLowerInvariant())
}

function Read-PlaniFichierTexte {
    # Texte d'un fichier avec son encodage (UTF-8 avec ou sans BOM, UTF-16, sinon Windows-1252), pour le reecrire a l'identique.
    param([Parameter(Mandatory = $true)][string]$LiteralPath)

    $bytes = [System.IO.File]::ReadAllBytes($LiteralPath)
    if ($bytes.Length -ge 3 -and $bytes[0] -eq 239 -and $bytes[1] -eq 187 -and $bytes[2] -eq 191) {
        return [pscustomobject]@{ Text = [System.Text.Encoding]::UTF8.GetString($bytes, 3, $bytes.Length - 3); Encoding = (New-Object System.Text.UTF8Encoding $true) }
    }
    if ($bytes.Length -ge 2 -and $bytes[0] -eq 255 -and $bytes[1] -eq 254) {
        return [pscustomobject]@{ Text = [System.Text.Encoding]::Unicode.GetString($bytes, 2, $bytes.Length - 2); Encoding = (New-Object System.Text.UnicodeEncoding $false, $true) }
    }
    $utf8Strict = New-Object System.Text.UTF8Encoding $false, $true
    try {
        return [pscustomobject]@{ Text = $utf8Strict.GetString($bytes); Encoding = (New-Object System.Text.UTF8Encoding $false) }
    }
    catch {
        $ansi = [System.Text.Encoding]::GetEncoding(1252)
        return [pscustomobject]@{ Text = $ansi.GetString($bytes); Encoding = $ansi }
    }
}

function Save-PlaniConfigValues {
    # Ecrit des valeurs (cle = valeur ; entiers, ou booleens ecrits $true / $false) dans le profil actif uniquement : _CONFIG\plani_prod.ps1 (fichier utilise) et sa variante "plani_prod - <profil>.ps1"
    # (celle dont le contenu, hors ces cles, est identique au fichier actif), pour qu'un retour a ce profil ne perde pas les valeurs. L'autre profil n'est pas touche.
    # Si le profil actif n'est pas identifiable, seul plani_prod.ps1 est ecrit. Une cle absente est ajoutee a la fin de la table $Config.
    # Retourne les noms des fichiers ecrits.
    param(
        [Parameter(Mandatory = $true)][string]$ConfigPath,
        [Parameter(Mandatory = $true)]$Values
    )

    $dir = [System.IO.Path]::GetDirectoryName($ConfigPath)
    $base = [System.IO.Path]::GetFileNameWithoutExtension($ConfigPath)
    $normaliser = {
        param([string]$Texte, $Cles)
        $lignes = New-Object System.Collections.Generic.List[string]
        foreach ($ligne in ($Texte -split "`r?`n")) {
            $ignore = $false
            foreach ($cle in $Cles) {
                if ($ligne -match ('^\s*' + [regex]::Escape([string]$cle) + '\s*=')) { $ignore = $true; break }
            }
            if (-not $ignore) { [void]$lignes.Add($ligne.TrimEnd()) }
        }
        return (($lignes.ToArray() -join "`n").TrimEnd())
    }
    $files = New-Object System.Collections.Generic.List[string]
    if (Test-Path -LiteralPath $ConfigPath -PathType Leaf) {
        [void]$files.Add($ConfigPath)
        $cles = @($Values.Keys)
        $texteActif = & $normaliser ([string](Read-PlaniFichierTexte -LiteralPath $ConfigPath).Text) $cles
        $correspondants = New-Object System.Collections.Generic.List[string]
        foreach ($variante in @(Get-ChildItem -LiteralPath $dir -Filter ($base + ' - *.ps1') -File -ErrorAction SilentlyContinue)) {
            $texteVariante = & $normaliser ([string](Read-PlaniFichierTexte -LiteralPath $variante.FullName).Text) $cles
            if ($texteVariante -ceq $texteActif) { [void]$correspondants.Add($variante.FullName) }
        }
        if ($correspondants.Count -eq 1) { [void]$files.Add($correspondants[0]) }
    }
    $ecrits = New-Object System.Collections.Generic.List[string]
    foreach ($file in $files) {
        $info = Read-PlaniFichierTexte -LiteralPath $file
        $text = [string]$info.Text
        $eol = "`n"
        if ($text.Contains("`r`n")) { $eol = "`r`n" }
        foreach ($name in @($Values.Keys)) {
            $valeur = [string][int]$Values[$name]
            if ($Values[$name] -is [bool]) { $valeur = $(if ($Values[$name]) { '$true' } else { '$false' }) }
            $motif = '(?m)^([ \t]*' + [regex]::Escape([string]$name) + '[ \t]*=[ \t]*)[^\r\n]*'
            if ([regex]::IsMatch($text, $motif)) {
                $trouve = [regex]::Match($text, $motif)
                $text = $text.Substring(0, $trouve.Index) + $trouve.Groups[1].Value + $valeur + $text.Substring($trouve.Index + $trouve.Length)
                continue
            }
            $debutTable = [regex]::Match($text, '(?m)^\$Config\s*=\s*@\{')
            if (-not $debutTable.Success) { throw ('Table $Config introuvable dans ' + $file) }
            $fin = [regex]::Match($text.Substring($debutTable.Index), '(?m)^\}')
            if (-not $fin.Success) { throw ('Fin de la table $Config introuvable dans ' + $file) }
            $position = $debutTable.Index + $fin.Index
            $text = $text.Substring(0, $position) + '    ' + $name + ' = ' + $valeur + $eol + $text.Substring($position)
        }
        [System.IO.File]::WriteAllText($file, $text, $info.Encoding)
        [void]$ecrits.Add([System.IO.Path]::GetFileName($file))
    }
    return $ecrits.ToArray()
}

function Get-PlaniPostesParLigne {
    # Noms de poste distincts de chaque ligne (postes.json), "Poste n" dans l'ordre numerique puis les autres par ordre alphabetique.
    param(
        [Parameter(Mandatory = $true)][string]$DataDir,
        [string[]]$Lignes
    )

    $resultat = @{}
    $path = Join-Path $DataDir 'postes.json'
    if (-not (Test-Path -LiteralPath $path -PathType Leaf)) { return $resultat }
    $parsed = [System.IO.File]::ReadAllText($path, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
    if ($null -eq $parsed -or $null -eq $parsed.Postes) { return $resultat }
    foreach ($suffix in $Lignes) {
        $noms = New-Object System.Collections.Generic.List[string]
        $vus = @{}
        foreach ($poste in @($parsed.Postes)) {
            if ($null -eq $poste.PSObject.Properties['Ligne'] -or $null -eq $poste.PSObject.Properties['Poste']) { continue }
            if (([string]$poste.Ligne).Trim() -ne $suffix) { continue }
            $nom = ([string]$poste.Poste).Trim()
            if ([string]::IsNullOrWhiteSpace($nom) -or $vus.ContainsKey($nom.ToLowerInvariant())) { continue }
            $vus[$nom.ToLowerInvariant()] = $true
            [void]$noms.Add($nom)
        }
        $tries = @($noms.ToArray() | Sort-Object @{ Expression = { if ($_ -match '(?i)^poste\s*(\d+)$') { [int]$Matches[1] } else { 1000 } } }, @{ Expression = { $_ } })
        $resultat[$suffix] = $tries
    }
    return $resultat
}

function Get-PlaniSopCommandes {
    # Commandes dont les SOP sont relevees pour l'onglet Pilot :
    #  - celles de Pilot dont la date d'entree EL est comprise entre J - Depuis et J + Jusqua (inclus) ;
    #  - celles des plannings de ligne (veille, jour, jours suivants), toujours relevees.
    param(
        $PilotRows,
        $Lignes,
        $CommandeParVp,
        $VanMethode,
        [datetime]$Day,
        [int]$Depuis,
        [int]$Jusqua
    )

    $debut = $Day.Date.AddDays(-$Depuis)
    $fin = $Day.Date.AddDays($Jusqua)
    $liste = New-Object System.Collections.Generic.List[object]
    $vus = @{}
    $vansPlanifies = @{}
    if ($null -ne $Lignes -and $null -ne $CommandeParVp) {
        foreach ($ligne in $Lignes) {
            if ($null -eq $ligne -or -not $ligne.Ready -or $null -eq $ligne.Rows) { continue }
            $index = 0
            foreach ($tableRow in $ligne.Rows) {
                if ($index -lt 1) { $index++; continue }
                $index++
                $cellules = @($tableRow)
                if ($cellules.Count -lt 3) { continue }
                $van = ([string]$cellules[0]).Trim()
                $vp = [string]$cellules[2]
                if ([string]::IsNullOrWhiteSpace($van) -or [string]::IsNullOrWhiteSpace($vp) -or -not $CommandeParVp.ContainsKey($vp)) { continue }
                foreach ($bit in ([string]$CommandeParVp[$vp]).Split(',')) {
                    $cle = ConvertTo-PlaniCommandeKey $bit
                    if ([string]::IsNullOrWhiteSpace($cle)) { continue }
                    if (-not $vansPlanifies.ContainsKey($cle)) { $vansPlanifies[$cle] = New-Object System.Collections.Generic.List[string] }
                    if (-not $vansPlanifies[$cle].Contains($van)) { [void]$vansPlanifies[$cle].Add($van) }
                }
            }
        }
    }
    if ($null -ne $PilotRows) {
        foreach ($pilotRow in $PilotRows) {
            if ($null -eq $pilotRow -or $pilotRow.Date -isnot [datetime]) { continue }
            if ($pilotRow.Date.Date -lt $debut -or $pilotRow.Date.Date -gt $fin) { continue }
            $cle = ConvertTo-PlaniCommandeKey ([string]$pilotRow.Numero)
            if ([string]::IsNullOrWhiteSpace($cle) -or $vus.ContainsKey($cle)) { continue }
            $vus[$cle] = $true
            $methode = Resolve-PlaniMethodeVan -Van ([string]$pilotRow.Van) -VanMethode $VanMethode
            if ([string]::IsNullOrWhiteSpace($methode) -and $vansPlanifies.ContainsKey($cle)) {
                foreach ($vanPlanifie in $vansPlanifies[$cle]) {
                    $methode = Resolve-PlaniMethodeVan -Van $vanPlanifie -VanMethode $VanMethode
                    if (-not [string]::IsNullOrWhiteSpace($methode)) { break }
                }
            }
            [void]$liste.Add([pscustomobject]@{ Key = $cle; Numero = ([string]$pilotRow.Numero).Trim(); Methode = $methode; Origine = 'Pilot' })
        }
    }
    foreach ($cle in @($vansPlanifies.Keys | Sort-Object)) {
        if ($vus.ContainsKey($cle)) { continue }
        $vus[$cle] = $true
        $methode = ''
        foreach ($vanPlanifie in $vansPlanifies[$cle]) {
            $methode = Resolve-PlaniMethodeVan -Van $vanPlanifie -VanMethode $VanMethode
            if (-not [string]::IsNullOrWhiteSpace($methode)) { break }
        }
        [void]$liste.Add([pscustomobject]@{ Key = $cle; Numero = $cle; Methode = $methode; Origine = 'Planning' })
    }
    return $liste.ToArray()
}

function Get-PlaniSopParCommande {
    # Pour chaque commande : lignes (EG0, EL0, NG0) puis postes ayant des SOP, avec leur tableau (lecture unique grace au cache).
    param(
        $Commandes,
        $PathPosteMap,
        $PostesParLigne,
        $Noms,
        [Parameter(Mandatory = $true)]$CachePartage,
        [string[]]$Lignes = @('EG0', 'EL0', 'NG0')
    )

    $resultat = @{}
    $liste = @($Commandes)
    $total = $liste.Count
    $compteur = 0
    foreach ($commande in $liste) {
        $compteur++
        $lignesCommande = New-Object System.Collections.Generic.List[object]
        $sansMethode = [string]::IsNullOrWhiteSpace([string]$commande.Methode)
        $nbPostes = 0
        if (-not $sansMethode) {
            foreach ($suffix in $Lignes) {
                if ($null -eq $PathPosteMap -or -not $PathPosteMap.ContainsKey($suffix) -or $null -eq $PostesParLigne -or -not $PostesParLigne.ContainsKey($suffix)) { continue }
                $postes = New-Object System.Collections.Generic.List[object]
                foreach ($nomPoste in @($PostesParLigne[$suffix])) {
                    $cle = ([string]$nomPoste).ToLowerInvariant()
                    if (-not $PathPosteMap[$suffix].ContainsKey($cle)) { continue }
                    $rapport = Get-PlaniTableauPoste -Methode ([string]$commande.Methode) -Relatives @($PathPosteMap[$suffix][$cle]) -Noms $Noms -CachePartage $CachePartage
                    if ($null -ne $rapport) {
                        [void]$postes.Add(@{ Poste = [string]$nomPoste; Rapport = $rapport })
                        $nbPostes++
                    }
                }
                if ($postes.Count -gt 0) {
                    [void]$lignesCommande.Add(@{ Ligne = $suffix; Postes = $postes.ToArray() })
                }
            }
        }
        $resultat[[string]$commande.Key] = [pscustomobject]@{ SansMethode = $sansMethode; Lignes = $lignesCommande }
        if ($sansMethode) {
            Write-PlaniLog -Text ('  SOP ' + $compteur + '/' + $total + ' : ' + $commande.Numero + ' (' + $commande.Origine + ') : dossier methode introuvable') -ColorName 'Gold'
        }
        else {
            Write-PlaniLog -Text ('  SOP ' + $compteur + '/' + $total + ' : ' + $commande.Numero + ' (' + $commande.Origine + ') : ' + $nbPostes + ' poste(s) avec SOP') -ColorName 'Blue'
        }
    }
    return $resultat
}

function Get-PlaniProprietairesCellules {
    param(
        $Rows,
        [datetime]$Day,
        $VanMethode,
        $PostePaths,
        $Noms,
        $CachePartage = $null
    )

    $authors = @{}
    # Cache partage entre les lignes : dossiers deja lus (Dossiers) et tableaux PowerPoint deja construits (Tableaux).
    if ($null -eq $CachePartage) { $CachePartage = @{} }
    if (-not $CachePartage.ContainsKey('Dossiers')) { $CachePartage['Dossiers'] = @{} }
    if (-not $CachePartage.ContainsKey('Tableaux')) { $CachePartage['Tableaux'] = @{} }
    $list = New-Object System.Collections.ArrayList
    foreach ($row in $Rows) {
        [void]$list.Add($row)
    }
    if ($list.Count -eq 0 -or $null -eq $PostePaths) {
        return $authors
    }
    $fenetreDates = @(Get-PlaniTractionRowsDates -Rows $list -Day $Day)
    $header = @($list[0])
    $labels = New-Object string[] 13
    for ($poste = 0; $poste -lt 13; $poste++) {
        $label = ''
        if ($header.Count -gt ($poste + 3)) {
            $label = [string]$header[$poste + 3]
        }
        if ([string]::IsNullOrWhiteSpace($label)) {
            $label = 'Poste ' + ($poste + 1)
        }
        $labels[$poste] = $label
    }
    for ($rowIndex = 1; $rowIndex -lt $list.Count; $rowIndex++) {
        $row = @($list[$rowIndex])
        $van = ''
        if ($row.Count -gt 0) {
            $van = [string]$row[0]
        }
        if ([string]::IsNullOrWhiteSpace($van)) {
            continue
        }
        $methode = Resolve-PlaniMethodeVan -Van $van -VanMethode $VanMethode
        for ($poste = 0; $poste -lt 13; $poste++) {
            $raw = ''
            if ($row.Count -gt ($poste + 3)) {
                $raw = [string]$row[$poste + 3]
            }
            $affichee = Resolve-PlaniHeure -Value $raw -Day $Day -Dates $fenetreDates
            if ($null -eq $affichee) {
                continue
            }
            $heure = [string]$affichee.Heure
            $posteKey = $labels[$poste].Trim().ToLowerInvariant()
            Write-PlaniLog -Text ('  ' + $van.Trim() + '   ' + $labels[$poste] + '   ' + $heure) -ColorName 'Blue'
            if ([string]::IsNullOrWhiteSpace($methode)) {
                Write-PlaniLog -Text '    VAN absente de la base commandes' -ColorName 'Gold'
                continue
            }
            if (-not $PostePaths.ContainsKey($posteKey)) {
                Write-PlaniLog -Text '    poste absent de postes.json' -ColorName 'Gold'
                continue
            }
            $rapportPoste = Get-PlaniTableauPoste -Methode $methode -Relatives @($PostePaths[$posteKey]) -Noms $Noms -CachePartage $CachePartage -Detail
            if ($null -ne $rapportPoste) {
                $authors[$van.Trim().ToLowerInvariant() + '|' + $posteKey] = [pscustomobject]@{
                    Auteurs = [string]$rapportPoste['auteurs']
                    Rapport = $rapportPoste
                }
            }
        }
    }
    return $authors
}

function ConvertTo-PlaniJsonText {
    param([AllowNull()][string]$Text)
    if ($null -eq $Text) {
        return '""'
    }
    $escaped = $Text.Replace('\', '\\').Replace('"', '\"').Replace("`r", '').Replace("`n", '\n').Replace("`t", '\t').Replace('<', '\u003c')
    return '"' + $escaped + '"'
}

function ConvertTo-PlaniCommandeKey {
    param([AllowNull()][string]$Value)

    $text = ([string]$Value).Trim()
    if ($text -match '^(?<n>\d+)[\.,]0+$') {
        $text = $Matches['n']
    }
    if ([string]::IsNullOrWhiteSpace($text)) {
        return ''
    }
    if ($text.Length -gt 2 -and $text.EndsWith('SA', [System.StringComparison]::OrdinalIgnoreCase)) {
        $text = $text.Substring(0, $text.Length - 2).Trim()
    }
    return $text.ToUpperInvariant()
}

function New-PlaniLigneTable {
    param(
        [object[]]$Rows,
        $CommandeParVp,
        [object[]]$Modeles,
        $Auteurs,
        $SuiveurParCommande,
        $OpenCommandes,
        [datetime]$Day = ([datetime]::Today),
        [string]$Ligne = ''
    )

    $tractionList = @($Rows)
    $fenetreDates = @(Get-PlaniTractionRowsDates -Rows $tractionList -Day $Day)
    $header = @()
    if ($tractionList.Count -gt 0) {
        $header = @($tractionList[0])
    }

    $head = New-Object System.Text.StringBuilder
    foreach ($label in @('VAN', 'Marché', 'Commande', 'Modèle', 'Date')) {
        [void]$head.Append('<th>' + (ConvertTo-PlaniHtmlText $label) + '</th>')
    }
    $posteLabels = New-Object string[] 13
    for ($poste = 0; $poste -lt 13; $poste++) {
        $label = ''
        if ($header.Count -gt ($poste + 3)) {
            $label = [string]$header[$poste + 3]
        }
        if ([string]::IsNullOrWhiteSpace($label)) {
            $label = 'Poste ' + ($poste + 1)
        }
        $posteLabels[$poste] = $label
        [void]$head.Append('<th>' + (ConvertTo-PlaniHtmlText $label) + '</th>')
    }

    $body = New-Object System.Text.StringBuilder
    for ($rowIndex = 1; $rowIndex -lt $tractionList.Count; $rowIndex++) {
        $row = @($tractionList[$rowIndex])
        $van = ''
        $marche = ''
        $vp = ''
        if ($row.Count -gt 0) { $van = [string]$row[0] }
        if ($row.Count -gt 1) { $marche = [string]$row[1] }
        if ($row.Count -gt 2) { $vp = [string]$row[2] }
        $numero = ''
        if ($null -ne $CommandeParVp -and $CommandeParVp.ContainsKey($vp)) {
            $numero = [string]$CommandeParVp[$vp]
        }
        Add-PlaniCommandesAffichees $numero
        $modele = Resolve-PlaniModele -Vp $vp -Modeles $Modeles
        $suiveur = ''
        $rabe = ''
        $assistant = ''
        $rmelec = ''
        $rmv = ''
        if (-not [string]::IsNullOrWhiteSpace($numero) -and $null -ne $SuiveurParCommande) {
            $rmNoms = New-Object System.Collections.Generic.List[string]
            $rmvNoms = New-Object System.Collections.Generic.List[string]
            $suiveurNoms = New-Object System.Collections.Generic.List[string]
            $raNoms = New-Object System.Collections.Generic.List[string]
            $assistantNoms = New-Object System.Collections.Generic.List[string]
            foreach ($bit in $numero.Split(',')) {
                $key = $bit.Trim()
                if ([string]::IsNullOrWhiteSpace($key) -or -not $SuiveurParCommande.ContainsKey($key)) {
                    continue
                }
                $hit = $SuiveurParCommande[$key]
                $nomSuiveur = [string]$hit.Suiveur
                $nomRa = [string]$hit.RaBe
                $nomAssistant = [string]$hit.Assistant
                $nomRm = [string]$hit.RmElec
                $nomRmv = ''
                if ($null -ne $hit.PSObject.Properties['Rmv']) { $nomRmv = [string]$hit.Rmv }
                if (-not [string]::IsNullOrWhiteSpace($nomRmv) -and -not $rmvNoms.Contains($nomRmv)) {
                    [void]$rmvNoms.Add($nomRmv)
                }
                if (-not [string]::IsNullOrWhiteSpace($nomRm) -and -not $rmNoms.Contains($nomRm)) {
                    [void]$rmNoms.Add($nomRm)
                }
                if (-not [string]::IsNullOrWhiteSpace($nomSuiveur) -and -not $suiveurNoms.Contains($nomSuiveur)) {
                    [void]$suiveurNoms.Add($nomSuiveur)
                }
                if (-not [string]::IsNullOrWhiteSpace($nomRa) -and -not $raNoms.Contains($nomRa)) {
                    [void]$raNoms.Add($nomRa)
                }
                if (-not [string]::IsNullOrWhiteSpace($nomAssistant) -and -not $assistantNoms.Contains($nomAssistant)) {
                    [void]$assistantNoms.Add($nomAssistant)
                }
            }
            $suiveur = $suiveurNoms -join ', '
            $rabe = $raNoms -join ', '
            $assistant = $assistantNoms -join ', '
            $rmelec = $rmNoms -join ', '
            $rmv = $rmvNoms -join ', '
        }
        $ouvertNiveau = 0
        if ($null -ne $OpenCommandes -and -not [string]::IsNullOrWhiteSpace($numero)) {
            foreach ($bit in $numero.Split(',')) {
                $openKey = ConvertTo-PlaniCommandeKey $bit
                if (-not [string]::IsNullOrWhiteSpace($openKey) -and $OpenCommandes.ContainsKey($openKey)) {
                    $niveau = ConvertTo-PlaniOpenLevel $OpenCommandes[$openKey]
                    if ($ouvertNiveau -eq 0 -or $niveau -lt $ouvertNiveau) { $ouvertNiveau = $niveau }
                }
            }
        }
        $rowClass = ''
        if ($ouvertNiveau -gt 0) {
            $rowClass = Get-PlaniOpenRowClass -Level $ouvertNiveau
        }
        [void]$body.Append('<tr' + $rowClass + ' data-suiveur="' + (ConvertTo-PlaniHtmlText $suiveur) + '" data-rabe="' + (ConvertTo-PlaniHtmlText $rabe) + '" data-assistant="' + (ConvertTo-PlaniHtmlText $assistant) + '" data-rmelec="' + (ConvertTo-PlaniHtmlText $rmelec) + '" data-rmv="' + (ConvertTo-PlaniHtmlText $rmv) + '">')
        [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $van) + '</td>')
        [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $marche) + '</td>')
        [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $numero) + '</td>')
        [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $modele) + '</td>')
        $dateTexte = ''
        $dateClasse = 'date'
        if ($row.Count -gt 3) {
            $premiere = Resolve-PlaniHeure -Value ([string]$row[3]) -Day $Day -Dates $fenetreDates
            if ($null -ne $premiere) {
                $dateTexte = $premiere.Date.ToString('dd/MM/yyyy')
                if ($premiere.Veille) {
                    $dateClasse += ' veille'
                }
                elseif (-not $premiere.Suivant) {
                    $dateClasse += ' courant'
                }
            }
        }
        [void]$body.Append('<td class="' + $dateClasse + '">' + (ConvertTo-PlaniHtmlText $dateTexte) + '</td>')
        for ($poste = 0; $poste -lt 13; $poste++) {
            $heure = ''
            $classe = 'heure'
            if ($row.Count -gt ($poste + 3)) {
                $affichee = Resolve-PlaniHeure -Value ([string]$row[$poste + 3]) -Day $Day -Dates $fenetreDates
                if ($null -ne $affichee) {
                    $heure = [string]$affichee.Heure
                    if ($affichee.Veille) {
                        $classe += ' veille'
                    }
                    if ($affichee.Suivant) {
                        $classe += ' suivant'
                    }
                }
            }
            $dataAttr = ''
            if (-not [string]::IsNullOrWhiteSpace($heure) -and $null -ne $Auteurs -and -not [string]::IsNullOrWhiteSpace($van)) {
                $authorKey = $van.Trim().ToLowerInvariant() + '|' + $posteLabels[$poste].Trim().ToLowerInvariant()
                if ($Auteurs.ContainsKey($authorKey)) {
                    $info = $Auteurs[$authorKey]
                    $rapport = $null
                    if ($info -isnot [string]) {
                        $rapport = $info.Rapport
                    }
                    if ($null -ne $rapport) {
                        $rapportId = [string]$rapport['id']
                        $dataAttr = ' data-rapport="' + $rapportId + '"'
                        $script:PlaniRapportsGlobaux[$rapportId] = $rapport
                    }
                }
            }
            [void]$body.Append('<td class="' + $classe + '"' + $dataAttr + '>' + (ConvertTo-PlaniHtmlText $heure) + '</td>')
        }
        [void]$body.Append('</tr>')
    }
    if ($body.Length -eq 0) {
        [void]$body.Append('<tr><td colspan="18">Aucune commande pour la date precedente, le jour ou les deux dates suivantes.</td></tr>')
    }

    $zoneId = 'rapport-' + $Ligne

    return '<div class="wrap"><div class="grille"><table><thead><tr>' + $head.ToString() + '</tr></thead><tbody>' + $body.ToString() + '</tbody></table></div><section class="rapport" id="' + $zoneId + '"><p class="vide">Cliquez sur une cellule pour afficher la commande.</p></section></div>'
}

function ConvertTo-PlaniRapportsJson {
    # Tableaux PowerPoint / Auteur de la page, une seule fois chacun : { "p1": { "dossiers": [ { "dossier": ..., "fichiers": [ { "nom": ..., "auteur": ..., "date": ... } ] } ] } }
    # Le chemin d'un fichier (dossier + \ + nom) n'est ecrit que s'il differe de cette forme.
    param($Rapports)

    if ($null -eq $Rapports -or $Rapports.Count -eq 0) {
        return '{}'
    }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($rapportId in @($Rapports.Keys | Sort-Object)) {
        $rapport = $Rapports[$rapportId]
        $dossiersJson = New-Object System.Collections.Generic.List[string]
        foreach ($dossier in @($rapport['dossiers'])) {
            $dossierTexte = [string]$dossier['dossier']
            $fichiersJson = New-Object System.Collections.Generic.List[string]
            foreach ($fichier in @($dossier['fichiers'])) {
                $item = '{"nom":' + (ConvertTo-PlaniJsonText ([string]$fichier['nom'])) + ',"auteur":' + (ConvertTo-PlaniJsonText ([string]$fichier['auteur'])) + ',"date":' + (ConvertTo-PlaniJsonText ([string]$fichier['date']))
                $attendu = $dossierTexte.TrimEnd('\') + '\' + [string]$fichier['nom']
                if (-not ([string]$fichier['chemin']).Equals($attendu, [System.StringComparison]::OrdinalIgnoreCase)) {
                    $item += ',"chemin":' + (ConvertTo-PlaniJsonText ([string]$fichier['chemin']))
                }
                [void]$fichiersJson.Add($item + '}')
            }
            [void]$dossiersJson.Add('{"dossier":' + (ConvertTo-PlaniJsonText $dossierTexte) + ',"fichiers":[' + ($fichiersJson -join ',') + ']}')
        }
        [void]$parts.Add((ConvertTo-PlaniJsonText ([string]$rapportId)) + ':{"dossiers":[' + ($dossiersJson -join ',') + ']}')
    }
    return '{' + ($parts -join ',') + '}'
}

function ConvertTo-PlaniSopJson {
    # SOP par commande : { "periode": { depuis, jusqua }, "commandes": { "<cle>": { "lignes": [ { "ligne": "EG0", "postes": [ ["Poste 8", "p3"], ... ] } ], "sansMethode": true } } }
    # Les tableaux (identifiants p1, p2...) sont ajoutes au registre commun de la page.
    param($SopParCommande, $Periode)

    $depuis = 0
    $jusqua = 0
    if ($null -ne $Periode) {
        $depuis = [int]$Periode.Depuis
        $jusqua = [int]$Periode.Jusqua
    }
    $parts = New-Object System.Collections.Generic.List[string]
    if ($null -ne $SopParCommande) {
        foreach ($key in @($SopParCommande.Keys | Sort-Object)) {
            $entree = $SopParCommande[$key]
            $lignesJson = New-Object System.Collections.Generic.List[string]
            foreach ($ligne in $entree.Lignes) {
                $postesJson = New-Object System.Collections.Generic.List[string]
                foreach ($poste in @($ligne['Postes'])) {
                    $rapport = $poste['Rapport']
                    $id = [string]$rapport['id']
                    $script:PlaniRapportsGlobaux[$id] = $rapport
                    [void]$postesJson.Add('[' + (ConvertTo-PlaniJsonText ([string]$poste['Poste'])) + ',' + (ConvertTo-PlaniJsonText $id) + ']')
                }
                [void]$lignesJson.Add('{"ligne":' + (ConvertTo-PlaniJsonText ([string]$ligne['Ligne'])) + ',"postes":[' + ($postesJson -join ',') + ']}')
            }
            $sans = ''
            if ($entree.SansMethode) { $sans = ',"sansMethode":true' }
            [void]$parts.Add((ConvertTo-PlaniJsonText ([string]$key)) + ':{"lignes":[' + ($lignesJson -join ',') + ']' + $sans + '}')
        }
    }
    return '{"periode":{"depuis":' + $depuis + ',"jusqua":' + $jusqua + '},"commandes":{' + ($parts -join ',') + '}}'
}

function ConvertTo-PlaniLiaisonJson {
    param($ItemsByCommand)

    if ($null -eq $ItemsByCommand -or $ItemsByCommand.Count -eq 0) {
        return '{}'
    }
    $parts = New-Object System.Collections.Generic.List[string]
    foreach ($key in @($ItemsByCommand.Keys)) {
        $entry = $ItemsByCommand[$key]
        if ($null -eq $entry) { continue }
        $rows = New-Object System.Collections.Generic.List[string]
        foreach ($item in $entry) {
            if ($null -eq $item) { continue }
            [void]$rows.Add('{"dateDemande":' + (ConvertTo-PlaniJsonText ([string]$item.DateDemande)) + ',"demandeur":' + (ConvertTo-PlaniJsonText ([string]$item.Demandeur)) + ',"probleme":' + (ConvertTo-PlaniJsonText ([string]$item.Probleme)) + ',"responsable":' + (ConvertTo-PlaniJsonText ([string]$item.Responsable)) + ',"dateResolution":' + (ConvertTo-PlaniJsonText ([string]$item.DateResolution)) + ',"solution":' + (ConvertTo-PlaniJsonText ([string]$item.Solution)) + ',"priorite":' + [string](ConvertTo-PlaniOpenLevel $item.Priorite) + ',"niveau":' + (ConvertTo-PlaniJsonText ([string]$item.Niveau)) + '}')
        }
        if ($rows.Count -eq 0) { continue }
        [void]$parts.Add((ConvertTo-PlaniJsonText ([string]$key)) + ':[' + ($rows.ToArray() -join ',') + ']')
    }
    if ($parts.Count -eq 0) {
        return '{}'
    }
    return '{' + ($parts.ToArray() -join ',') + '}'
}

function Get-PlaniPlanFileNames {
    # Noms des fichiers du dossier des plans (sans sous-dossiers), triés sans tenir compte de la casse.
    param([string]$PlansDir)

    if ([string]::IsNullOrWhiteSpace($PlansDir) -or -not (Test-Path -LiteralPath $PlansDir -PathType Container)) {
        return , [string[]]@()
    }
    $names = New-Object System.Collections.Generic.List[string]
    foreach ($file in [System.IO.Directory]::EnumerateFiles($PlansDir)) {
        [void]$names.Add([System.IO.Path]::GetFileName($file))
    }
    $array = $names.ToArray()
    [Array]::Sort($array, [System.StringComparer]::OrdinalIgnoreCase)
    return , $array
}

function Find-PlaniPlanFiles {
    # Fichiers (ordre alphabétique) dont le nom commence par le n° de plan, quelle que soit la fin du nom et l'extension.
    # Ceux où le n° de plan est suivi d'un séparateur (point, tiret, espace...) passent avant ceux où il est suivi d'un chiffre ou d'une lettre.
    # Au plus $Max fichiers sont retenus.
    param(
        [string[]]$Names,
        [string]$Plan,
        [int]$Max = 10
    )

    $prefix = ([regex]::Replace(([string]$Plan).Trim(), '[\\/:*?"<>|]', '_'))
    if ([string]::IsNullOrWhiteSpace($prefix) -or $null -eq $Names -or $Names.Count -eq 0) {
        return @()
    }
    $low = 0
    $high = $Names.Count
    while ($low -lt $high) {
        $mid = $low + [int][Math]::Floor(($high - $low) / 2)
        if ([string]::Compare($Names[$mid], $prefix, [System.StringComparison]::OrdinalIgnoreCase) -lt 0) { $low = $mid + 1 } else { $high = $mid }
    }
    $separated = New-Object System.Collections.Generic.List[string]
    $others = New-Object System.Collections.Generic.List[string]
    for ($i = $low; $i -lt $Names.Count; $i++) {
        $name = $Names[$i]
        if (-not $name.StartsWith($prefix, [System.StringComparison]::OrdinalIgnoreCase)) { break }
        if ($name.Length -eq $prefix.Length -or -not [char]::IsLetterOrDigit($name[$prefix.Length])) {
            [void]$separated.Add($name)
        }
        else {
            [void]$others.Add($name)
        }
    }
    $all = New-Object System.Collections.Generic.List[string]
    $all.AddRange($separated)
    $all.AddRange($others)
    if ($all.Count -gt $Max) { $all.RemoveRange($Max, $all.Count - $Max) }
    return @($all.ToArray())
}
function ConvertTo-PlaniResumeJson {
    param(
        $Index,
        [string[]]$PlanFiles = @(),
        [bool]$PlanScan = $false
    )

    if ($null -eq $Index -or $Index.Count -eq 0) {
        return '{}'
    }
    $parts = New-Object System.Collections.Generic.List[string]
    $seen = @{}
    foreach ($key in @($Index.Keys)) {
        $item = $Index[$key]
        if ($null -eq $item) { continue }
        $lookup = ConvertTo-PlaniCommandeKey ([string]$item.Numero)
        if ([string]::IsNullOrWhiteSpace($lookup)) {
            $lookup = ConvertTo-PlaniCommandeKey ([string]$key)
        }
        if ([string]::IsNullOrWhiteSpace($lookup) -or $seen.ContainsKey($lookup)) { continue }
        $seen[$lookup] = $true
        $vans = New-Object System.Collections.Generic.List[string]
        foreach ($van in @($item.Vans)) {
            if ([string]::IsNullOrWhiteSpace([string]$van)) { continue }
            [void]$vans.Add((ConvertTo-PlaniJsonText ([string]$van)))
        }
        $plans = New-Object System.Collections.Generic.List[string]
        foreach ($plan in @($item.Plans)) {
            if ($null -eq $plan -or [string]::IsNullOrWhiteSpace([string]$plan.Plan)) { continue }
            $planFileJson = ''
            if ($PlanScan) {
                $found = New-Object System.Collections.Generic.List[string]
                foreach ($foundName in @(Find-PlaniPlanFiles -Names $PlanFiles -Plan ([string]$plan.Plan))) {
                    [void]$found.Add((ConvertTo-PlaniJsonText ([string]$foundName)))
                }
                $planFileJson = $found.ToArray() -join ','
            }
            [void]$plans.Add('{"ft":' + (ConvertTo-PlaniJsonText ([string]$plan.Ft)) + ',"plan":' + (ConvertTo-PlaniJsonText ([string]$plan.Plan)) + ',"fichiers":[' + $planFileJson + ']}')
        }
        $body = '{"numero":' + (ConvertTo-PlaniJsonText ([string]$item.Numero)) + ',"affaire":' + (ConvertTo-PlaniJsonText ([string]$item.Affaire)) + ',"client":' + (ConvertTo-PlaniJsonText ([string]$item.Client)) + ',"vp":' + (ConvertTo-PlaniJsonText ([string]$item.Vp)) + ',"modele":' + (ConvertTo-PlaniJsonText ([string]$item.Modele)) + ',"pathCommande":' + (ConvertTo-PlaniJsonText ([string]$item.PathCommande)) + ',"pathMethode":' + (ConvertTo-PlaniJsonText ([string]$item.PathMethode)) + ',"vans":[' + ($vans.ToArray() -join ',') + '],"plans":[' + ($plans.ToArray() -join ',') + ']}'
        [void]$parts.Add((ConvertTo-PlaniJsonText $lookup) + ':' + $body)
    }
    if ($parts.Count -eq 0) {
        return '{}'
    }
    return '{' + ($parts.ToArray() -join ',') + '}'
}

function Get-PlaniMarcheParVan {
    param($Lignes)

    $map = @{}
    if ($null -eq $Lignes) { return $map }
    foreach ($ligne in $Lignes) {
        if ($null -eq $ligne -or -not $ligne.Ready -or $null -eq $ligne.Rows) { continue }
        $header = $true
        foreach ($row in $ligne.Rows) {
            if ($header) { $header = $false; continue }
            if ($null -eq $row) { continue }
            $van = ''
            $marche = ''
            if ($row -is [System.Array]) {
                if ($row.Length -gt 0) { $van = [string]$row[0] }
                if ($row.Length -gt 1) { $marche = [string]$row[1] }
            }
            elseif ($row -is [System.Collections.IList]) {
                if ($row.Count -gt 0) { $van = [string]$row[0] }
                if ($row.Count -gt 1) { $marche = [string]$row[1] }
            }
            $van = $van.Trim()
            $marche = $marche.Trim()
            if ([string]::IsNullOrWhiteSpace($van) -or [string]::IsNullOrWhiteSpace($marche)) { continue }
            if (-not $map.ContainsKey($van)) { $map[$van] = $marche }
        }
    }
    return $map
}

function Get-PlaniPilotRows {
    param(
        $SuiveurParCommande,
        $MarcheParVan,
        $OpenCommandes,
        [datetime]$Day,
        $Resumes = $null
    )

    $list = New-Object System.Collections.Generic.List[object]
    # Liste de depart : toutes les commandes de commandes-db.zip (resumes).
    # La date d'entree EL reste celle du pilotage (EntreeEl), rattachee par numero quand elle existe.
    if ($null -eq $Resumes) { return $list }
    $seuil = $Day.Date.AddDays(-60)
    $culture = [cultureinfo]::GetCultureInfo('fr-FR')
    $seen = @{}
    foreach ($resumeKey in @($Resumes.Keys)) {
        $item = $Resumes[$resumeKey]
        if ($null -eq $item) { continue }
        $numero = ([string]$item.Numero).Trim()
        if ([string]::IsNullOrWhiteSpace($numero)) { $numero = ([string]$resumeKey).Trim() }
        $openKey = ConvertTo-PlaniCommandeKey $numero
        if ([string]::IsNullOrWhiteSpace($openKey) -or $seen.ContainsKey($openKey)) { continue }
        $hit = $null
        if ($null -ne $SuiveurParCommande) {
            foreach ($candidate in @($numero, $openKey, [string]$resumeKey)) {
                if ([string]::IsNullOrWhiteSpace($candidate)) { continue }
                if ($SuiveurParCommande.ContainsKey($candidate)) {
                    $hit = $SuiveurParCommande[$candidate]
                    break
                }
            }
        }
        $text = ''
        if ($null -ne $hit) { $text = ([string]$hit.EntreeEl).Trim() }
        $semaine = ''
        if ($null -ne $item.PSObject.Properties['SemainePassage']) { $semaine = ([string]$item.SemainePassage).Trim() }
        $date = [datetime]::MinValue
        $parsed = $false
        if (-not [string]::IsNullOrWhiteSpace($text)) {
            $parsed = [datetime]::TryParseExact($text, 'dd/MM/yyyy', $culture, [System.Globalization.DateTimeStyles]::None, [ref]$date)
        }
        $dansFenetre = $parsed -and $date.Date -gt $seuil
        if (-not $dansFenetre -and [string]::IsNullOrWhiteSpace($semaine)) { continue }
        if (-not $parsed -and -not [string]::IsNullOrWhiteSpace($semaine)) {
            $parsed = [datetime]::TryParseExact($semaine, 'dd/MM/yyyy', $culture, [System.Globalization.DateTimeStyles]::None, [ref]$date)
        }
        $seen[$openKey] = $true
        $van = ''
        $suiveur = ''
        $rabe = ''
        $assistant = ''
        $rmelec = ''
        $rmv = ''
        $modele = ''
        if ($null -ne $hit) {
            $van = ([string]$hit.Van).Trim()
            $suiveur = [string]$hit.Suiveur
            $rabe = [string]$hit.RaBe
            $assistant = [string]$hit.Assistant
            $rmelec = [string]$hit.RmElec
            if ($null -ne $hit.PSObject.Properties['Rmv']) { $rmv = [string]$hit.Rmv }
            $modele = ([string]$hit.Modele).Trim()
        }
        if ([string]::IsNullOrWhiteSpace($modele)) { $modele = ([string]$item.Modele).Trim() }
        $marche = ''
        if (-not [string]::IsNullOrWhiteSpace($van) -and $null -ne $MarcheParVan -and $MarcheParVan.ContainsKey($van)) {
            $marche = [string]$MarcheParVan[$van]
        }
        $client = ([string]$item.Client).Trim()
        if (-not [string]::IsNullOrWhiteSpace($client)) { $marche = $client }
        $ouvert = $false
        $niveau = 1
        if ($null -ne $OpenCommandes -and $OpenCommandes.ContainsKey($openKey)) {
            $ouvert = $true
            $niveau = ConvertTo-PlaniOpenLevel $OpenCommandes[$openKey]
        }
        $dateValue = $null
        if ($parsed) { $dateValue = $date }
        [void]$list.Add([pscustomobject]@{
            Date      = $dateValue
            Van       = $van
            Marche    = $marche
            Numero    = $numero
            Modele    = $modele
            Suiveur   = $suiveur
            RaBe      = $rabe
            Assistant = $assistant
            RmElec    = $rmelec
            Rmv       = $rmv
            SemainePassage = $semaine
            Ouvert    = $ouvert
            Niveau    = $niveau
        })
    }
    Write-Output -NoEnumerate $list
}

function Get-PlaniPilotPointStats {
    # Points BE ouverts (probleme sans solution ni date de resolution) des commandes de l'onglet Pilot,
    # par niveau (colonne M : 1, 2, 3), repartis selon la date Entree EL de la commande :
    # Proche = de J (compris) a J + 5 (compris), Passe = strictement avant J.
    param(
        $Rows,
        $LiaisonItems,
        [datetime]$Day = ([datetime]::Today)
    )

    $stats = @{}
    foreach ($niveau in 1, 2, 3) { $stats[$niveau] = [pscustomobject]@{ Qt = 0; Proche = 0; Passe = 0 } }
    if ($null -eq $Rows -or $null -eq $LiaisonItems) { return $stats }
    $debut = $Day.Date
    $fin = $Day.Date.AddDays(5)
    $seen = @{}
    foreach ($pilotRow in $Rows) {
        if ($null -eq $pilotRow) { continue }
        $key = ConvertTo-PlaniCommandeKey ([string]$pilotRow.Numero)
        if ([string]::IsNullOrWhiteSpace($key) -or $seen.ContainsKey($key) -or -not $LiaisonItems.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $dateEntree = $null
        if ($pilotRow.Date -is [datetime]) { $dateEntree = $pilotRow.Date.Date }
        foreach ($item in $LiaisonItems[$key]) {
            if ($null -eq $item) { continue }
            if ([string]::IsNullOrWhiteSpace([string]$item.Probleme) -or -not [string]::IsNullOrWhiteSpace([string]$item.Solution) -or -not [string]::IsNullOrWhiteSpace([string]$item.DateResolution)) { continue }
            $niveau = ConvertTo-PlaniOpenLevel $item.Priorite
            $stats[$niveau].Qt++
            if ($null -ne $dateEntree) {
                if ($dateEntree -lt $debut) { $stats[$niveau].Passe++ }
                elseif ($dateEntree -le $fin) { $stats[$niveau].Proche++ }
            }
        }
    }
    return $stats
}

function New-PlaniPilotPanel {
    param(
        $Rows,
        [datetime]$Day = ([datetime]::Today),
        $LiaisonItems = $null,
        [string]$EchangeLogoDataUri = ''
    )

    $body = New-Object System.Text.StringBuilder
    $count = 0
    if ($null -ne $Rows) {
        foreach ($row in ($Rows | Sort-Object Date, Numero)) {
            if ($null -eq $row) { continue }
            $count++
            Add-PlaniCommandesAffichees ([string]$row.Numero)
            $rowClass = ''
            if ($row.Ouvert) { $rowClass = Get-PlaniOpenRowClass -Level ([int]$row.Niveau) }
            $dateText = ''
            $jourPlus = ''
            $ecartAttr = ''
            $rmValue = ''
            if ($null -ne $row.PSObject.Properties['RmElec']) { $rmValue = [string]$row.RmElec }
            $rmvValue = ''
            if ($null -ne $row.PSObject.Properties['Rmv']) { $rmvValue = [string]$row.Rmv }
            if ($row.Date -is [datetime]) {
                $dateText = $row.Date.ToString('dd/MM/yyyy')
                $ecart = [int]($row.Date.Date - $Day.Date).TotalDays
                $ecartAttr = ' data-ecart="' + $ecart + '"'
                if ($ecart -gt 0) { $jourPlus = 'J - ' + $ecart }
                elseif ($ecart -lt 0) { $jourPlus = 'J + ' + (-$ecart) }
                else { $jourPlus = 'J' }
            }
            [void]$body.Append('<tr' + $rowClass + $ecartAttr + ' data-suiveur="' + (ConvertTo-PlaniHtmlText $row.Suiveur) + '" data-rabe="' + (ConvertTo-PlaniHtmlText $row.RaBe) + '" data-assistant="' + (ConvertTo-PlaniHtmlText $row.Assistant) + '" data-rmelec="' + (ConvertTo-PlaniHtmlText $rmValue) + '" data-rmv="' + (ConvertTo-PlaniHtmlText $rmvValue) + '">')
            [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $row.Van) + '</td>')
            [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $row.Marche) + '</td>')
            [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $row.Numero) + '</td>')
            [void]$body.Append('<td>' + (ConvertTo-PlaniHtmlText $row.Modele) + '</td>')
            [void]$body.Append('<td class="date">' + (ConvertTo-PlaniHtmlText $dateText) + '</td>')
            [void]$body.Append('<td class="date">' + (ConvertTo-PlaniHtmlText $jourPlus) + '</td>')
            [void]$body.Append('</tr>')
        }
    }
    if ($count -eq 0) {
        return '<p class="wip">Aucune commande avec une entrée EL après J - 60, ni semaine de passage.</p>'
    }
    $head = ''
    $indexEntete = 0
    foreach ($label in @('1er VAN', 'Marché', 'Commande', 'Modèle', 'Entrée EL', 'J±')) {
        $head += '<th>' + (ConvertTo-PlaniHtmlText $label)
        if ($indexEntete -lt 3) {
            $head += '<input class="filtre-col" type="text" data-col="' + $indexEntete + '" size="1" aria-label="Filtrer ' + (ConvertTo-PlaniHtmlText $label) + '" autocomplete="off">'
        }
        $head += '</th>'
        $indexEntete++
    }
    $stats = Get-PlaniPilotPointStats -Rows $Rows -LiaisonItems $LiaisonItems -Day $Day
    $totalQt = [int]$stats[1].Qt + [int]$stats[2].Qt + [int]$stats[3].Qt
    $totalProche = [int]$stats[1].Proche + [int]$stats[2].Proche + [int]$stats[3].Proche
    $totalPasse = [int]$stats[1].Passe + [int]$stats[2].Passe + [int]$stats[3].Passe
    $statsHtml = '<table class="pilot-stats"><thead><tr><th colspan="4">Points BE ouverts</th></tr><tr><th>Niv</th><th>Qt</th><th>J-5 &agrave; J</th><th>&lt; J</th></tr></thead><tbody>'
    foreach ($niveau in 1, 2, 3) {
        $statsHtml += '<tr><td class="niv" data-niv="' + $niveau + '" data-col="qt">' + $niveau + '</td><td data-niv="' + $niveau + '" data-col="qt">' + [int]$stats[$niveau].Qt + '</td><td data-niv="' + $niveau + '" data-col="proche">' + [int]$stats[$niveau].Proche + '</td><td data-niv="' + $niveau + '" data-col="passe">' + [int]$stats[$niveau].Passe + '</td></tr>'
    }
    $statsHtml += '<tr class="total"><td class="niv" data-niv="TT" data-col="qt">TT</td><td data-niv="TT" data-col="qt">' + $totalQt + '</td><td data-niv="TT" data-col="proche">' + $totalProche + '</td><td data-niv="TT" data-col="passe">' + $totalPasse + '</td></tr></tbody></table>'
    $logoEchangeHtml = ''
    if (-not [string]::IsNullOrWhiteSpace($EchangeLogoDataUri)) {
        $lienEchange = 'https://ivecogroup.sharepoint.com/:x:/r/sites/TableaudeliaisonEPMBEHS2/Shared%20Documents/EPM_BE/Tableau%20de%20liaison%20EPM%20%26%20BE%20HS.xlsm?d=w044e446d8a13404c8c4724bd01af861c&csf=1&web=1&e=3byWqu'
        $titreEchange = 'Tableau de liaison EPM & BE HS'
        $logoEchangeHtml = '<a class="lien-echange" href="' + (ConvertTo-PlaniHtmlText $lienEchange) + '" target="_blank" rel="noopener noreferrer" title="' + (ConvertTo-PlaniHtmlText $titreEchange) + '"><img alt="' + (ConvertTo-PlaniHtmlText $titreEchange) + '" src="' + $EchangeLogoDataUri + '"></a>'
    }
    $filtreHtml = '<div class="pilot-filtre"><label><input type="checkbox" id="filtre-ouverts"> Filtre les points ouverts</label>' + $statsHtml + $logoEchangeHtml + '</div>'
    return '<div class="wrap pilot"><div class="pilot-haut">' + $filtreHtml + '<div class="grille"><table><thead><tr>' + $head + '</tr></thead><tbody>' + $body.ToString() + '</tbody></table></div></div><section class="rapport" id="rapport-PILOT"><p class="vide">Cliquez sur une cellule pour afficher la commande.</p></section></div>'
}

function Get-PlaniPngDataUri {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    return ('data:image/png;base64,' + [Convert]::ToBase64String($bytes))
}

function Get-PlaniLogoDataUri {
    param([string]$Directory)

    foreach ($extension in @('png', 'jpg', 'jpeg', 'gif', 'svg', 'webp')) {
        $candidate = Join-Path $Directory ('logo.' + $extension)
        if (-not (Test-Path -LiteralPath $candidate -PathType Leaf)) { continue }
        $mime = 'image/' + $extension
        if ($extension -eq 'jpg') { $mime = 'image/jpeg' }
        elseif ($extension -eq 'svg') { $mime = 'image/svg+xml' }
        $bytes = [System.IO.File]::ReadAllBytes($candidate)
        return ('data:' + $mime + ';base64,' + [Convert]::ToBase64String($bytes))
    }
    return ''
}

function Get-PlaniMeteoJson {
    # Meteo du jour a Annonay (Open-Meteo, sans cle), embarquee dans la page comme valeur de secours ; 'null' si indisponible.
    $url = 'https://api.open-meteo.com/v1/forecast?latitude=45.2394&longitude=4.6706&current=temperature_2m,relative_humidity_2m,apparent_temperature,is_day,precipitation,weather_code,wind_speed_10m,wind_direction_10m,wind_gusts_10m&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum,precipitation_probability_max,wind_speed_10m_max&timezone=Europe%2FParis&forecast_days=1'
    try {
        try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
        $reponse = Invoke-WebRequest -Uri $url -UseBasicParsing -TimeoutSec 8
        $texte = [System.Text.Encoding]::UTF8.GetString($reponse.RawContentStream.ToArray()).Trim()
        $json = $texte | ConvertFrom-Json
        if ($null -eq $json -or $null -eq $json.current) { return 'null' }
        Write-PlaniLog -Text 'Météo d''Annonay intégrée à la page.' -ColorName 'Green'
        return ($texte -replace '<', '\u003c')
    }
    catch {
        Write-PlaniLog -Text ('Météo d''Annonay indisponible : ' + $_.Exception.Message) -ColorName 'Gold'
        return 'null'
    }
}

function New-PlaniProdHtml {
    param(
        $CommandeParVp,
        $SuiveurParCommande,
        [object[]]$Modeles,
        $Lignes,
        [datetime]$Day,
        $OpenCommandes,
        $LiaisonItems,
        $PilotRows,
        $Resumes,
        [string]$LogoDataUri = '',
        [string]$EchangeLogoDataUri = '',
        [string]$PlansDir = '',
        $SopParCommande = $null,
        $SopPeriode = $null,
        [bool]$Vue3D = $false
    )

    $script:PlaniCommandesAffichees.Clear()
    $script:PlaniRapportsGlobaux = @{}
    $logoHtml = ''
    $h1Title = ' title="R&eacute;alis&eacute; par Franck Ginhoux"'
    $faviconHtml = ''
    if (-not [string]::IsNullOrWhiteSpace($LogoDataUri)) {
        $faviconHtml = '<link rel="icon" href="' + $LogoDataUri + '">'
        $logoHtml = '<img class="logo" alt="Logo" title="R&eacute;alis&eacute; par Franck Ginhoux" src="' + $LogoDataUri + '">' + "`n"
        $h1Title = ''
    }
    $culture = [cultureinfo]::GetCultureInfo('fr-FR')
    $title = $Day.ToString('dddd d MMMM yyyy', $culture)
    if ($title.Length -gt 0) {
        $title = $title.Substring(0, 1).ToUpper() + $title.Substring(1)
    }

    # Ordre des onglets : Pilot, puis EL0, NG0 et EG0 (les autres lignes ensuite).
    $ordreLignes = @('EL0', 'NG0', 'EG0')
    $lignesOrdonnees = @($Lignes | Sort-Object -Property @{ Expression = {
        $position = [array]::IndexOf($ordreLignes, ([string]$_.Suffix).ToUpperInvariant())
        if ($position -lt 0) { $position = $ordreLignes.Count }
        $position
    } })
    $active = 'PILOT'
    $liaisonJson = ConvertTo-PlaniLiaisonJson $LiaisonItems
    $planFiles = @()
    $planScan = $false
    if (-not [string]::IsNullOrWhiteSpace($PlansDir) -and (Test-Path -LiteralPath $PlansDir -PathType Container)) {
        $planFiles = Get-PlaniPlanFileNames -PlansDir $PlansDir
        $planScan = $true
    }
    $suiviJson = ConvertTo-PlaniResumeJson -Index $Resumes -PlanFiles $planFiles -PlanScan $planScan
    $plansConfigJson = '{"dossier":' + (ConvertTo-PlaniJsonText $PlansDir) + ',"extension":".tif","scan":' + $(if ($planScan) { 'true' } else { 'false' }) + '}'

    $tabs = New-Object System.Text.StringBuilder
    $panels = New-Object System.Text.StringBuilder
    [void]$tabs.Append('<button type="button" class="tab on" role="tab" data-ligne="PILOT" aria-selected="true">Pilot</button>')
    [void]$panels.Append('<section id="ligne-PILOT" class="panel on" role="tabpanel">')
    [void]$panels.Append((New-PlaniPilotPanel -Rows $PilotRows -Day $Day -LiaisonItems $LiaisonItems -EchangeLogoDataUri $EchangeLogoDataUri))
    [void]$panels.Append('</section>')
    foreach ($ligne in $lignesOrdonnees) {
        $suffix = [string]$ligne.Suffix
        $on = ($suffix -eq $active)
        $tabClass = 'tab'
        $panelClass = 'panel'
        $selected = 'false'
        if ($on) {
            $tabClass = 'tab on'
            $panelClass = 'panel on'
            $selected = 'true'
        }
        [void]$tabs.Append('<button type="button" class="' + $tabClass + '" role="tab" data-ligne="' + $suffix + '" aria-selected="' + $selected + '">' + (ConvertTo-PlaniHtmlText $suffix) + '</button>')
        [void]$panels.Append('<section id="ligne-' + $suffix + '" class="' + $panelClass + '" role="tabpanel">')
        if ($ligne.Ready) {
            [void]$panels.Append((New-PlaniLigneTable -Rows @($ligne.Rows) -CommandeParVp $CommandeParVp -SuiveurParCommande $SuiveurParCommande -Modeles $Modeles -Auteurs $ligne.Auteurs -OpenCommandes $OpenCommandes -Day $Day -Ligne $suffix))
        }
        else {
            [void]$panels.Append('<p class="wip">En cours de construction</p>')
        }
        [void]$panels.Append('</section>')
    }

    $sopJson = ConvertTo-PlaniSopJson -SopParCommande $SopParCommande -Periode $SopPeriode
    $rapportsJson = ConvertTo-PlaniRapportsJson $script:PlaniRapportsGlobaux
    $meteoJson = Get-PlaniMeteoJson

    $vue3dJs = $(if ($Vue3D) { 'true' } else { 'false' })
    $threeHtml = ''
    if ($Vue3D) {
        # Three.js (r149, licence MIT) integre dans la page pour qu'elle reste autonome.
        $threePath = Join-Path $PSScriptRoot 'three.min.js'
        if (Test-Path -LiteralPath $threePath -PathType Leaf) {
            $threeHtml = '<script>' + [System.IO.File]::ReadAllText($threePath) + '</script>' + "`n"
        }
    }

    $html = @"
<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Planif Prod — $title</title>
$faviconHtml
<style>
body { font-family: Segoe UI, sans-serif; margin: 16px; color: #1c2830; background: #f7f4ee; }
.entete { display: flex; align-items: center; gap: 14px; margin: 0 0 14px; }
.entete .logo { height: 64px; width: auto; display: block; }
h1 { margin: 0; font-size: 26px; cursor: default; }
p.jour { margin: 2px 0 0; font-size: 15px; color: #5c6b73; }
tr.jour td { font-weight: 700; }
.tabs { display: flex; gap: 6px; margin: 0 0 12px; }
.tab { font: inherit; font-size: 15px; border: 1px solid #1f4e5f; background: #fff; color: #1f4e5f; padding: 8px 18px; border-radius: 8px 8px 0 0; cursor: pointer; }
.tab.on { background: #1f4e5f; color: #fff; }
.panel { display: none; }
.panel.on { display: block; }
.wip { margin: 0; background: #fff; border: 1px solid #e4dccb; padding: 28px 16px; color: #5c6b73; font-size: 18px; }
.wrap { overflow-x: auto; }
.grille { overflow-y: auto; overflow-x: clip; width: max-content; }
table { border-collapse: collapse; background: #fff; }
.grille table { border-collapse: separate; border-spacing: 0; }
th, td { border: 1px solid #e4dccb; padding: 4px 6px; text-align: left; vertical-align: middle; font-size: 12px; white-space: nowrap; }
.grille th, .grille td { border-width: 0 1px 1px 0; }
.grille tr > :first-child { border-left-width: 1px; }
.grille thead th { border-top-width: 1px; }
th { background: #1f4e5f; color: #fff; position: sticky; top: 0; z-index: 2; text-align: center; }
tr:nth-child(even) td { background: #fbf8f2; }
td { cursor: pointer; }
td.heure, td.date { text-align: center; font-variant-numeric: tabular-nums; }
td.heure:not(.veille):not(.suivant) { font-weight: 700; }
td.heure.veille, td.date.veille { color: rgba(28, 40, 48, 0.5); font-weight: 400; }
td.date.courant { font-weight: 700; }
td.heure.suivant { font-weight: 400; }
td.heure.proche { font-style: italic; text-decoration: underline; }
tr.ouvert td,
tr.ouvert td.heure.veille,
tr.ouvert td.date.veille { color: #c0392b; }
tr.ouvert-2 td,
tr.ouvert-2 td.heure.veille,
tr.ouvert-2 td.date.veille { color: #e67e00; }
tr.ouvert-3 td,
tr.ouvert-3 td.heure.veille,
tr.ouvert-3 td.date.veille { color: #b89b00; }
td.piste, tr:nth-child(even) td.piste { background: #fff4c4; }
th.piste { background: #fff4c4; color: #1c2830; }
td.actif, tr:nth-child(even) td.actif { background: #ffe56a; }
.rapport { box-sizing: border-box; margin-top: 14px; background: #fff; border: 1px solid #e4dccb; padding: 12px 14px; min-height: 72px; }
.fiche { display: flex; flex-wrap: wrap; gap: 10px 22px; margin: 0 0 12px; }
.fiche p { margin: 0; min-width: 120px; font-size: 14px; }
.fiche span { display: block; color: #5c6b73; font-size: 11px; margin-bottom: 2px; }
.rapport h3 { margin: 0 0 8px; font-size: 15px; }
.colonnes { display: grid; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) minmax(0, 1fr); gap: 14px; align-items: start; }
.colonnes.avec-3d { grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) minmax(0, 1.15fr); }
.col-milieu, .col-droite { border-left: 1px solid #e4dccb; padding-left: 14px; }
.col-droite { min-height: 60px; }
.vue3d { width: 100%; background: #eef2f4; border: 1px solid #e4dccb; }
.vue3d canvas { display: block; }
.rapport table.plans { width: auto; min-width: 60%; }
.rapport table.plans td { color: #1c2830; white-space: nowrap; }
.plan-fichiers a { display: block; }
.rapport table { width: 100%; margin: 0; }
.rapport th { position: static; }
.rapport td { cursor: default; white-space: normal; }
.rapport td.date-modif { white-space: nowrap; width: 1%; }
.rapport a { color: #1f4e5f; cursor: pointer; }
.rapport tr.dossier td { background: #f4efe6; color: #5c6b73; font-size: 12px; word-break: break-all; }
.rapport .vide { margin: 0; color: #5c6b73; }
.suivi { margin: 0 0 12px; border: 1px solid #1f4e5f; background: #f7f4ee; padding: 8px 12px; }
.suivi p { margin: 0; font-size: 13px; line-height: 1.45; }
.suivi a { color: #1f4e5f; }
.suivi h3 { margin: 8px 0 4px; font-size: 13px; }
.suivi table.plans { margin: 2px 0 0; }
.explo { margin: 0 0 12px; border: 1px solid #1f4e5f; background: #fff; padding: 8px 12px; }
.explo h3 { margin: 0 0 6px; font-size: 13px; }
.explo .choix { display: flex; flex-wrap: wrap; align-items: center; gap: 6px 18px; margin: 0 0 8px; font-size: 13px; }
.explo select { font: inherit; font-size: 13px; padding: 2px 4px; }
.explo .explo-resultat table { margin-top: 4px; }
.rapport table.liaison { margin-top: 14px; }
.rapport table.liaison td { color: #1c2830; }
.rapport table.liaison td.niveau { width: 4%; text-align: center; }
.rapport table.liaison td.demandeur { width: 14%; white-space: nowrap; }
.rapport table.liaison td.responsable { width: 12%; white-space: nowrap; }
.rapport table.liaison td.date { width: 12%; white-space: nowrap; }
.rapport table.liaison td.ecoules { width: 7%; }
.rapport table.liaison td.ecoules.retard,
.rapport table.liaison tr:nth-child(even) td.ecoules.retard { font-weight: 700; background: #ffe56a; }
.rapport table.liaison tr.sans-solution td { color: #e57373; }
.rapport table.liaison tr.sans-solution.p2 td { color: #f0a030; }
.rapport table.liaison tr.sans-solution.p3 td { color: #c9a800; }
#ligne-PILOT .wrap.pilot { width: 100%; }
.pilot-haut { display: flex; align-items: flex-start; gap: 18px; }
.pilot-filtre { flex: none; }
.pilot-filtre label { display: flex; align-items: center; gap: 6px; margin: 0 0 8px; padding: 4px 8px; font-size: 13px; background: #fff; border: 1px solid #e4dccb; white-space: nowrap; cursor: pointer; }
table.pilot-stats { width: 100%; }
.pilot-filtre a.lien-echange { display: flex; justify-content: center; margin: 8px 0 0; }
.pilot-filtre a.lien-echange img { display: block; width: 48px; height: 48px; }
table.pilot-stats th { position: static; }
table.pilot-stats td { text-align: center; font-weight: 700; font-size: 13px; }
table.pilot-stats td.niv { background: #e9ecee; }
table.pilot-stats td { cursor: pointer; }
table.pilot-stats td:hover { background: #fff3c4; }
table.pilot-stats td.sel { outline: 2px solid #1f4e5f; outline-offset: -2px; background: #fff3c4; }
table.pilot-stats tr.total td { border-top: 2px solid #1f4e5f; }
#ligne-PILOT .grille th input.filtre-col { display: block; box-sizing: border-box; width: 100%; min-width: 0; margin: 3px 0 0; padding: 0 3px; height: 16px; border: 1px solid #c5d0d4; border-radius: 2px; background: #fff; color: #1c2830; font-family: Segoe UI, sans-serif; font-size: 11px; font-weight: 400; line-height: 14px; }
#ligne-PILOT .rapport { width: 100%; }
p.jour[title] { cursor: help; }
h1 .galette { position: relative; display: inline-block; vertical-align: middle; margin-right: 0.3em; line-height: 1; cursor: pointer; }
h1 .galette svg { display: block; }
h1 .galette .couronne { position: absolute; left: 50%; bottom: 55%; width: 0.95em; margin-left: -0.475em; pointer-events: none; transform-origin: 50% 100%; animation: couronne-roi 2.8s ease-in-out forwards; }
@keyframes couronne-roi { 0% { opacity: 0; transform: translateY(-18px) scale(0.7) rotate(-14deg); } 16% { opacity: 1; transform: translateY(0) scale(1.15) rotate(5deg); } 28% { opacity: 1; transform: translateY(0) scale(1) rotate(0); } 72% { opacity: 1; transform: translateY(0) scale(1) rotate(0); } 100% { opacity: 0; transform: translateY(-12px) scale(0.9) rotate(0); } }
h1 .meteo { display: inline-block; vertical-align: middle; margin-left: 0.4em; line-height: 1; cursor: help; }
@media (prefers-reduced-motion: reduce) { h1 .galette .couronne { animation-duration: 1.2s; } }
</style>
</head>
<body>
<div class="entete">
$logoHtml<div>
<h1$h1Title>Planif Prod</h1>
<p class="jour" data-jour="$($Day.ToString('yyyy-MM-dd'))">Généré le $($title.Substring(0, 1).ToLower() + $title.Substring(1))</p>
</div>
</div>
<div class="tabs" role="tablist">
$($tabs.ToString())
</div>
$($panels.ToString())
<script type="application/json" id="rapports-data">$rapportsJson</script>
<script type="application/json" id="meteo-data">$meteoJson</script>
<script type="application/json" id="sop-data">$sopJson</script>
<script type="application/json" id="liaison-data">$liaisonJson</script>
<script type="application/json" id="suivi-data">$suiviJson</script>
<script type="application/json" id="plans-config">$plansConfigJson</script>
$threeHtml<script>window.PLANI_3D = $vue3dJs;</script>
<script>
(function () {
  var tabs = document.querySelectorAll('[role="tab"]');
  function show(id) {
    for (var i = 0; i < tabs.length; i++) {
      var on = tabs[i].getAttribute('data-ligne') === id;
      tabs[i].className = on ? 'tab on' : 'tab';
      tabs[i].setAttribute('aria-selected', on ? 'true' : 'false');
      var panel = document.getElementById('ligne-' + tabs[i].getAttribute('data-ligne'));
      if (panel) panel.className = on ? 'panel on' : 'panel';
    }
    ajusterCadres();
  }
  function figerColonnesPilot() {
    var table = document.querySelector('#ligne-PILOT .grille table');
    if (!table || table.getAttribute('data-colonnes') === '1') return;
    var heads = table.querySelectorAll('thead tr th');
    if (!heads.length || !heads[0].offsetWidth) return;
    var total = 0;
    var cols = document.createElement('colgroup');
    for (var i = 0; i < heads.length; i++) {
      var largeur = heads[i].offsetWidth;
      total += largeur;
      var col = document.createElement('col');
      col.style.width = largeur + 'px';
      cols.appendChild(col);
    }
    table.insertBefore(cols, table.firstChild);
    table.style.tableLayout = 'fixed';
    table.style.width = total + 'px';
    table.setAttribute('data-colonnes', '1');
  }
  function ajusterCadres() {
    figerColonnesPilot();
    var panels = document.querySelectorAll('.panel.on');
    for (var p = 0; p < panels.length; p++) {
      var grille = panels[p].querySelector('.grille');
      var table = grille ? grille.querySelector('table') : null;
      var cadre = panels[p].querySelector('section.rapport');
      if (!table || !cadre) continue;
      var head = table.querySelector('thead tr');
      var rows = table.querySelectorAll('tbody > tr');
      if (grille && head && rows.length) {
        var height = head.offsetHeight;
        var count = rows.length < 10 ? rows.length : 10;
        for (var r = 0; r < count; r++) height += rows[r].offsetHeight;
        grille.style.maxHeight = height + 'px';
      }
      if (panels[p].id === 'ligne-PILOT') {
        cadre.style.width = '';
        calerGrille(grille, true);
      }
      else {
        cadre.style.width = table.offsetWidth + 'px';
        calerGrille(grille);
      }
    }
  }
  function joursEcoules(texte) {
    var bits = String(texte || '').replace(/^\s+|\s+$/g, '').split('/');
    if (bits.length !== 3) return '';
    var jj = parseInt(bits[0], 10);
    var mm = parseInt(bits[1], 10);
    var aa = parseInt(bits[2], 10);
    if (isNaN(jj) || isNaN(mm) || isNaN(aa)) return '';
    var now = new Date();
    var aujourdhui = Date.UTC(now.getFullYear(), now.getMonth(), now.getDate());
    var demande = Date.UTC(aa, mm - 1, jj);
    return String(Math.round((aujourdhui - demande) / 86400000));
  }
  function marquerJoursEcoules(cell) {
    var n = parseInt(String(cell.textContent || '').replace(/^\s+|\s+$/g, ''), 10);
    if (!isNaN(n) && n > 5) cell.className += (cell.className ? ' ' : '') + 'retard';
  }
  function dateDuJour() {
    var now = new Date();
    function deux(n) { return (n < 10 ? '0' : '') + n; }
    return deux(now.getDate()) + '/' + deux(now.getMonth() + 1) + '/' + now.getFullYear();
  }
  function cleDate(texte) {
    var bits = String(texte || '').split('/');
    if (bits.length !== 3) return 0;
    return parseInt(bits[2], 10) * 10000 + parseInt(bits[1], 10) * 100 + parseInt(bits[0], 10);
  }
  function calerGrille(grille, premiereDepuisJour) {
    if (!grille || grille.getAttribute('data-cale') === '1' || !grille.clientHeight) return;
    var cible = dateDuJour();
    var cleCible = cleDate(cible);
    var rows = grille.querySelectorAll('tbody > tr');
    var head = grille.querySelector('thead');
    var headH = head ? head.offsetHeight : 0;
    var trouve = false;
    for (var r = 0; r < rows.length; r++) {
      var cell = rows[r].children[4];
      var texteDate = cell ? (cell.textContent || '').replace(/^\s+|\s+$/g, '') : '';
      if (premiereDepuisJour) {
        if (cleDate(texteDate) < cleCible) continue;
        rows[r].className = (rows[r].className ? rows[r].className + ' ' : '') + 'jour';
      }
      else if (texteDate !== cible) continue;
      var delta = rows[r].getBoundingClientRect().top - grille.getBoundingClientRect().top - headH;
      grille.scrollTop += delta;
      trouve = true;
      break;
    }
    if (trouve || rows.length) grille.setAttribute('data-cale', '1');
  }
  for (var i = 0; i < tabs.length; i++) {
    tabs[i].addEventListener('click', function () {
      show(this.getAttribute('data-ligne'));
    });
  }

  var rapports = {};
  var rapportsNode = document.getElementById('rapports-data');
  if (rapportsNode) {
    try { rapports = JSON.parse(rapportsNode.textContent || '{}'); } catch (ignoreRapports) {}
  }
  var actif = null;
  var pistes = [];
  function vider(zone) {
    detruireVues3d(zone);
    while (zone.firstChild) zone.removeChild(zone.firstChild);
  }
  function sans(el, nom) {
    var parts = (el.className || '').split(/\s+/);
    var kept = [];
    for (var i = 0; i < parts.length; i++) {
      if (parts[i] && parts[i] !== nom) kept.push(parts[i]);
    }
    el.className = kept.join(' ');
  }
  function zoneDe(cell) {
    var panel = cell;
    while (panel && panel.className.indexOf('panel') < 0) panel = panel.parentElement;
    if (!panel) return null;
    return panel.querySelector('section.rapport');
  }
  function texte(cell) {
    return cell ? (cell.textContent || '').replace(/^\s+|\s+$/g, '') : '';
  }
  function hrefFichier(chemin) {
    var text = String(chemin || '').replace(/\//g, '\\');
    if (!text) return '';
    var unc = text.indexOf('\\\\') === 0;
    var bits = text.split('\\');
    var out = [];
    for (var i = 0; i < bits.length; i++) {
      if (!bits[i]) continue;
      if (!unc && out.length === 0 && /^[A-Za-z]:$/.test(bits[i])) out.push(bits[i]);
      else out.push(encodeURIComponent(bits[i]));
    }
    if (!out.length) return '';
    return unc ? ('file://' + out.join('/')) : ('file:///' + out.join('/'));
  }
  function tableDe(cell) {
    var table = cell;
    while (table && table.tagName !== 'TABLE') table = table.parentElement;
    return table;
  }
  function retirerPistes() {
    for (var i = 0; i < pistes.length; i++) sans(pistes[i], 'piste');
    pistes = [];
  }
  function poserPiste(el) {
    if (!el || el === actif) return;
    if ((el.className || '').indexOf('piste') < 0) el.className += (el.className ? ' ' : '') + 'piste';
    pistes.push(el);
  }
  function baliser(cell) {
    retirerPistes();
    if (actif) sans(actif, 'actif');
    actif = cell;
    if ((cell.className || '').indexOf('actif') < 0) cell.className += (cell.className ? ' ' : '') + 'actif';
    var row = cell.parentNode;
    var cells = row.children;
    var index = 0;
    for (var i = 0; i < cells.length; i++) {
      if (cells[i] === cell) index = i;
    }
    for (var c = 0; c < index; c++) poserPiste(cells[c]);
    var table = tableDe(cell);
    if (!table) return index;
    var heads = table.querySelectorAll('thead th');
    if (heads[index]) poserPiste(heads[index]);
    var rows = table.querySelectorAll('tbody tr');
    for (var r = 0; r < rows.length; r++) {
      if (rows[r] === row) break;
      if (rows[r].children[index]) poserPiste(rows[r].children[index]);
    }
    return index;
  }
  function champ(box, label, value) {
    var p = document.createElement('p');
    var s = document.createElement('span');
    s.textContent = label;
    p.appendChild(s);
    p.appendChild(document.createTextNode(value ? value : '—'));
    box.appendChild(p);
  }
  function placeholder(zone) {
    vider(zone);
    var vide = document.createElement('p');
    vide.className = 'vide';
    vide.textContent = 'Cliquez sur une cellule pour afficher la commande.';
    zone.appendChild(vide);
  }
  var liaisons = {};
  var liaisonNode = document.getElementById('liaison-data');
  if (liaisonNode) {
    try { liaisons = JSON.parse(liaisonNode.textContent || '{}'); } catch (ignoreLiaison) {}
  }
  var planConfig = { dossier: '', extension: '.tif' };
  var planConfigNode = document.getElementById('plans-config');
  if (planConfigNode) {
    try { planConfig = JSON.parse(planConfigNode.textContent || '{}'); } catch (ignorePlanConfig) {}
  }
  var suivis = {};
  var suiviNode = document.getElementById('suivi-data');
  if (suiviNode) {
    try { suivis = JSON.parse(suiviNode.textContent || '{}'); } catch (ignoreSuivi) {}
  }
  function cleCommande(value) {
    var text = (value || '').replace(/^\s+|\s+$/g, '');
    var coupe = text.match(/^(\d+)[.,]0+/);
    if (coupe) text = coupe[1];
    if (text.length > 2 && text.slice(-2).toUpperCase() === 'SA') text = text.slice(0, -2).replace(/\s+$/g, '');
    return text.toUpperCase();
  }
  function colonnes(parent) {
    var grille = document.createElement('div');
    grille.className = 'colonnes';
    var noms = ['gauche', 'milieu', 'droite'];
    var cols = {};
    for (var i = 0; i < noms.length; i++) {
      var col = document.createElement('div');
      col.className = 'col col-' + noms[i];
      grille.appendChild(col);
      cols[noms[i]] = col;
    }
    parent.appendChild(grille);
    return cols;
  }
  function hrefPlan(fichier) {
    return hrefFichier(String(planConfig.dossier).replace(/[\\\/]+$/, '') + '\\' + fichier);
  }
  function lienPlan(plan, fichiers) {
    var nom = String(plan || '').replace(/^\s+|\s+$/g, '');
    if (!nom || !planConfig.dossier) return document.createTextNode(nom);
    var liste = fichiers || [];
    if (!liste.length) {
      if (planConfig.scan) {
        var absent = document.createElement('span');
        absent.textContent = nom;
        absent.title = 'Aucun fichier commençant par ce n° de plan dans le dossier des plans (au moment de la mise à jour).';
        return absent;
      }
      liste = [nom.replace(/[\\\/:*?"<>|]/g, '_') + (planConfig.extension || '.tif')];
    }
    var boite = document.createElement('span');
    boite.className = 'plan-fichiers';
    for (var i = 0; i < liste.length; i++) {
      var cible = hrefPlan(liste[i]);
      if (!cible) continue;
      var lien = document.createElement('a');
      lien.textContent = liste[i];
      lien.href = cible;
      lien.target = '_blank';
      lien.title = 'Ouvrir ' + liste[i] + ' (plan ' + nom + ')';
      boite.appendChild(lien);
    }
    if (!boite.children.length) return document.createTextNode(nom);
    return boite;
  }
  function ajouterPlansCommande(col, brut, info) {
    var plans = (info && info.plans) ? info.plans : [];
    lienSuivi(col, 'Path BE', info ? info.pathCommande : '');
    lienSuivi(col, 'Path méthodes', info ? info.pathMethode : '');
    if (!plans.length) {
      var aucun = document.createElement('p');
      aucun.className = 'vide';
      aucun.textContent = 'Aucun plan pour ' + brut + '.';
      col.appendChild(aucun);
      return;
    }
    var table = document.createElement('table');
    table.className = 'plans';
    var body = document.createElement('tbody');
    for (var p = 0; p < plans.length; p++) {
      var tr = document.createElement('tr');
      var ftCell = document.createElement('td');
      ftCell.textContent = plans[p].ft || '';
      var planCell = document.createElement('td');
      planCell.appendChild(lienPlan(plans[p].plan, plans[p].fichiers));
      tr.appendChild(ftCell);
      tr.appendChild(planCell);
      body.appendChild(tr);
    }
    table.appendChild(body);
    col.appendChild(table);
  }  function ajouterLiaisons(zone, row) {
    if (!row || !row.children || row.children.length < 3) return;
    var numero = texte(row.children[2]);
    if (!numero) return;
    var bits = numero.split(',');
    var lignes = [];
    for (var i = 0; i < bits.length; i++) {
      var key = cleCommande(bits[i]);
      var list = liaisons[key];
      if (!list || !list.length) continue;
      for (var j = 0; j < list.length; j++) lignes.push(list[j]);
    }
    var filtreActif = document.getElementById('filtre-ouverts');
    if (filtreActif && filtreActif.checked && zone.id === 'rapport-PILOT') {
      var ouvertes = [];
      for (var o = 0; o < lignes.length; o++) {
        var probleme = (lignes[o].probleme || '').replace(/^\s+|\s+$/g, '');
        var sol = (lignes[o].solution || '').replace(/^\s+|\s+$/g, '');
        var dres = (lignes[o].dateResolution || '').replace(/^\s+|\s+$/g, '');
        if (probleme && !sol && !dres) ouvertes.push(lignes[o]);
      }
      lignes = ouvertes;
    }
    if (!lignes.length) return;
    var table = document.createElement('table');
    table.className = 'liaison';
    var head = document.createElement('thead');
    var headRow = document.createElement('tr');
    ['N°', 'Date de la demande', 'J écoulés', 'Demandeur', 'Problème', 'Responsable', 'Date de résolution', 'Solution'].forEach(function (label) {
      var th = document.createElement('th');
      th.textContent = label;
      headRow.appendChild(th);
    });
    head.appendChild(headRow);
    table.appendChild(head);
    var body = document.createElement('tbody');
    for (var r = 0; r < lignes.length; r++) {
      var tr = document.createElement('tr');
      var solution = lignes[r].solution || '';
      var dateResolution = lignes[r].dateResolution || '';
      if (!solution.replace(/^\s+|\s+$/g, '') && !dateResolution.replace(/^\s+|\s+$/g, '')) tr.className = 'sans-solution' + (lignes[r].priorite > 1 ? ' p' + lignes[r].priorite : '');
      var niveauCell = document.createElement('td');
      niveauCell.className = 'niveau';
      niveauCell.textContent = lignes[r].niveau || '';
      var dateDemandeCell = document.createElement('td');
      dateDemandeCell.className = 'date';
      dateDemandeCell.textContent = lignes[r].dateDemande || '';
      var joursCell = document.createElement('td');
      joursCell.className = 'date ecoules';
      joursCell.textContent = joursEcoules(lignes[r].dateDemande);
      if (zone.id === 'rapport-PILOT') marquerJoursEcoules(joursCell);
      var demandeurCell = document.createElement('td');
      demandeurCell.className = 'demandeur';
      demandeurCell.textContent = lignes[r].demandeur || '';
      var problemeCell = document.createElement('td');
      problemeCell.textContent = lignes[r].probleme || '';
      var responsableCell = document.createElement('td');
      responsableCell.className = 'responsable';
      responsableCell.textContent = lignes[r].responsable || '';
      var dateResolutionCell = document.createElement('td');
      dateResolutionCell.className = 'date';
      dateResolutionCell.textContent = lignes[r].dateResolution || '';
      var solutionCell = document.createElement('td');
      solutionCell.textContent = solution;
      tr.appendChild(niveauCell);
      tr.appendChild(dateDemandeCell);
      tr.appendChild(joursCell);
      tr.appendChild(demandeurCell);
      tr.appendChild(problemeCell);
      tr.appendChild(responsableCell);
      tr.appendChild(dateResolutionCell);
      tr.appendChild(solutionCell);
      body.appendChild(tr);
    }
    table.appendChild(body);
    zone.appendChild(table);
  }
  function ligneSuivi(bloc, label, value) {
    var p = document.createElement('p');
    p.textContent = label + ' : ' + (value || '');
    bloc.appendChild(p);
  }
  function lienSuivi(bloc, label, path) {
    var p = document.createElement('p');
    if (!path) {
      p.textContent = label + ' : (aucun)';
      bloc.appendChild(p);
      return;
    }
    var lien = document.createElement('a');
    lien.textContent = label;
    var cible = hrefFichier(path);
    if (cible) lien.href = cible;
    p.appendChild(lien);
    bloc.appendChild(p);
  }
  // Vue 3D du bus (Three.js r149) : rotation a la souris, zoom a la molette, clic sur une porte pour l'ouvrir ou la fermer.
  var vues3d = [];
  function detruireVues3d(zone) {
    var gardees = [];
    for (var i = 0; i < vues3d.length; i++) {
      var vue = vues3d[i];
      if (zone && !zone.contains(vue.hote)) { gardees.push(vue); continue; }
      vue.detruire();
    }
    vues3d = gardees;
  }
  function creerBus3d() {
    var groupe = new THREE.Group();
    var portes = [];
    var L = 12, H = 3.0, P = 2.55, bas = 0.45;
    var matCarrosserie = new THREE.MeshLambertMaterial({ color: 0xf2f4f6 });
    var matBande = new THREE.MeshLambertMaterial({ color: 0x1f4e5f });
    var matVitre = new THREE.MeshLambertMaterial({ color: 0x2b4a5e });
    var matPorte = new THREE.MeshLambertMaterial({ color: 0x3d6478 });
    var matPneu = new THREE.MeshLambertMaterial({ color: 0x1b1b1b });
    var matJante = new THREE.MeshLambertMaterial({ color: 0xb8bec4 });
    var matPhare = new THREE.MeshLambertMaterial({ color: 0xfff4c2 });
    var matFeu = new THREE.MeshLambertMaterial({ color: 0xc62828 });
    function boite(dx, dy, dz, mat, x, y, z, parent) {
      var m = new THREE.Mesh(new THREE.BoxGeometry(dx, dy, dz), mat);
      m.position.set(x, y, z);
      (parent || groupe).add(m);
      return m;
    }
    boite(L, H, P, matCarrosserie, 0, bas + H / 2, 0);
    boite(L + 0.02, 0.28, P + 0.02, matBande, 0, bas + 0.55, 0);
    boite(L - 0.6, 0.12, P - 0.3, matCarrosserie, 0, bas + H + 0.06, 0);
    // Vitres : flanc gauche, arriere, flanc droit (hors portes), pare-brise.
    boite(L - 1.6, 1.05, 0.04, matVitre, -0.3, bas + 2.05, -P / 2 - 0.01);
    boite(0.04, 1.05, P - 0.5, matVitre, -L / 2 - 0.01, bas + 2.05, 0);
    boite(0.05, 1.9, P - 0.3, matVitre, L / 2 + 0.01, bas + 1.75, 0);
    var zd = P / 2 + 0.01;
    boite(2.4, 1.05, 0.04, matVitre, 3.0, bas + 2.05, zd);
    boite(3.4, 1.05, 0.04, matVitre, -1.2, bas + 2.05, zd);
    boite(1.6, 1.05, 0.04, matVitre, -4.9, bas + 2.05, zd);
    // Roues.
    for (var r = 0; r < 4; r++) {
      var x = (r < 2) ? 3.9 : -3.7;
      var z = (r % 2 === 0) ? P / 2 - 0.12 : -P / 2 + 0.12;
      var pneu = new THREE.Mesh(new THREE.CylinderGeometry(0.5, 0.5, 0.32, 24), matPneu);
      pneu.rotation.x = Math.PI / 2;
      pneu.position.set(x, 0.5, z);
      groupe.add(pneu);
      var jante = new THREE.Mesh(new THREE.CylinderGeometry(0.24, 0.24, 0.34, 16), matJante);
      jante.rotation.x = Math.PI / 2;
      jante.position.set(x, 0.5, z);
      groupe.add(jante);
    }
    // Feux.
    boite(0.06, 0.22, 0.4, matPhare, L / 2 + 0.02, bas + 0.35, P / 2 - 0.4);
    boite(0.06, 0.22, 0.4, matPhare, L / 2 + 0.02, bas + 0.35, -P / 2 + 0.4);
    boite(0.06, 0.5, 0.22, matFeu, -L / 2 - 0.02, bas + 0.6, P / 2 - 0.3);
    boite(0.06, 0.5, 0.22, matFeu, -L / 2 - 0.02, bas + 0.6, -P / 2 + 0.3);
    // Portes doubles du flanc droit : avant pivotantes (vantaux vers l'exterieur), arriere coulissantes (vantaux le long de la carrosserie).
    function porte(nom, type, centre, largeur) {
      var hauteur = 2.25, yBas = bas + 0.05;
      var demi = largeur / 2;
      var vantaux = [];
      for (var v = 0; v < 2; v++) {
        var pivot = new THREE.Group();
        var sens = (v === 0) ? 1 : -1;
        pivot.position.set(centre + sens * demi, yBas, zd + 0.02);
        var vantail = new THREE.Mesh(new THREE.BoxGeometry(demi - 0.03, hauteur, 0.06), matPorte);
        vantail.position.set(-sens * demi / 2, hauteur / 2, 0);
        vantail.userData.porte = portes.length;
        pivot.add(vantail);
        var vitre = new THREE.Mesh(new THREE.BoxGeometry(demi - 0.25, hauteur * 0.62, 0.07), matVitre);
        vitre.position.set(-sens * demi / 2, hauteur * 0.6, 0);
        vitre.userData.porte = portes.length;
        pivot.add(vitre);
        groupe.add(pivot);
        vantaux.push({ pivot: pivot, sens: sens });
      }
      // Encadrement sombre autour de la baie.
      boite(largeur + 0.12, 0.08, 0.05, matBande, centre, yBas + hauteur + 0.04, zd);
      portes.push({ nom: nom, type: type, vantaux: vantaux, demi: demi, ouverte: false, t: 0 });
    }
    porte('avant', 'pivot', 4.75, 1.3);
    porte('arriere', 'coulisse', 1.2, 1.3);
    function appliquer(p) {
      var e = p.t * p.t * (3 - 2 * p.t);
      for (var v = 0; v < p.vantaux.length; v++) {
        var vt = p.vantaux[v];
        if (p.type === 'pivot') {
          vt.pivot.rotation.y = vt.sens * e * (Math.PI / 2) * 0.95;
        } else {
          vt.pivot.position.z = zd + 0.02 + e * 0.1;
          vt.pivot.position.x = vt.pivot.userData.x0 + vt.sens * e * (p.demi + 0.05);
        }
      }
    }
    for (var q = 0; q < portes.length; q++) {
      for (var w = 0; w < portes[q].vantaux.length; w++) portes[q].vantaux[w].pivot.userData.x0 = portes[q].vantaux[w].pivot.position.x;
    }
    return { groupe: groupe, portes: portes, appliquer: appliquer };
  }
  function ajouterVue3d(hote) {
    if (!window.THREE || !window.WebGLRenderingContext) {
      var indispo = document.createElement('p');
      indispo.className = 'vide';
      indispo.textContent = 'Vue 3D indisponible (Three.js ou WebGL absent).';
      hote.appendChild(indispo);
      return;
    }
    var cadre = document.createElement('div');
    cadre.className = 'vue3d';
    hote.appendChild(cadre);
    var largeur = Math.max(200, cadre.clientWidth || 320), hauteur = 300;
    var renderer;
    try { renderer = new THREE.WebGLRenderer({ antialias: true, alpha: false, preserveDrawingBuffer: true }); }
    catch (e) {
      var echec = document.createElement('p');
      echec.className = 'vide';
      echec.textContent = 'Vue 3D indisponible (WebGL).';
      hote.appendChild(echec);
      return;
    }
    renderer.setPixelRatio(Math.min(window.devicePixelRatio || 1, 2));
    renderer.setSize(largeur, hauteur, false);
    renderer.domElement.style.width = '100%';
    renderer.domElement.style.height = hauteur + 'px';
    cadre.appendChild(renderer.domElement);
    var scene = new THREE.Scene();
    scene.background = new THREE.Color(0xeef2f4);
    var camera = new THREE.PerspectiveCamera(38, largeur / hauteur, 0.1, 200);
    scene.add(new THREE.HemisphereLight(0xffffff, 0x8a8f94, 0.9));
    var soleil = new THREE.DirectionalLight(0xffffff, 0.7);
    soleil.position.set(8, 14, 10);
    scene.add(soleil);
    var sol = new THREE.Mesh(new THREE.CircleGeometry(11, 48), new THREE.MeshLambertMaterial({ color: 0xd9dee2 }));
    sol.rotation.x = -Math.PI / 2;
    scene.add(sol);
    var bus = creerBus3d();
    scene.add(bus.groupe);
    // Camera en orbite autour du bus.
    var cible = new THREE.Vector3(0, 1.6, 0);
    var orbite = { theta: 0.95, phi: 1.2, rayon: 17 };
    function placerCamera() {
      var s = Math.sin(orbite.phi);
      camera.position.set(cible.x + orbite.rayon * s * Math.sin(orbite.theta), cible.y + orbite.rayon * Math.cos(orbite.phi), cible.z + orbite.rayon * s * Math.cos(orbite.theta));
      camera.lookAt(cible);
    }
    placerCamera();
    var canvas = renderer.domElement;
    var glisser = null;
    var rayon = new THREE.Raycaster();
    function porteSous(ev) {
      var rect = canvas.getBoundingClientRect();
      var souris = new THREE.Vector2(((ev.clientX - rect.left) / rect.width) * 2 - 1, -((ev.clientY - rect.top) / rect.height) * 2 + 1);
      rayon.setFromCamera(souris, camera);
      var touches = rayon.intersectObjects(bus.groupe.children, true);
      for (var i = 0; i < touches.length; i++) {
        var idx = touches[i].object.userData.porte;
        if (idx !== undefined) return idx;
      }
      return -1;
    }
    canvas.addEventListener('mousedown', function (ev) {
      if (ev.button !== 0) return;
      glisser = { x: ev.clientX, y: ev.clientY, bouge: false };
      ev.preventDefault();
    });
    window.addEventListener('mousemove', function (ev) {
      if (!glisser) return;
      var dx = ev.clientX - glisser.x, dy = ev.clientY - glisser.y;
      if (Math.abs(dx) + Math.abs(dy) > 3) glisser.bouge = true;
      if (!glisser.bouge) return;
      orbite.theta -= dx * 0.01;
      orbite.phi = Math.max(0.15, Math.min(1.5, orbite.phi - dy * 0.01));
      glisser.x = ev.clientX;
      glisser.y = ev.clientY;
      canvas.style.cursor = 'grabbing';
    });
    window.addEventListener('mouseup', function (ev) {
      if (!glisser) return;
      var etaitClic = !glisser.bouge && ev.target === canvas;
      glisser = null;
      canvas.style.cursor = '';
      if (!etaitClic) return;
      var idx = porteSous(ev);
      if (idx >= 0) bus.portes[idx].ouverte = !bus.portes[idx].ouverte;
    });
    canvas.addEventListener('mousemove', function (ev) {
      if (glisser) return;
      canvas.style.cursor = porteSous(ev) >= 0 ? 'pointer' : 'grab';
    });
    canvas.addEventListener('wheel', function (ev) {
      ev.preventDefault();
      orbite.rayon = Math.max(8, Math.min(32, orbite.rayon * (ev.deltaY > 0 ? 1.1 : 0.9)));
    }, { passive: false });
    var actif = true, dernier = 0;
    function boucle(t) {
      if (!actif) return;
      var dt = dernier ? Math.min(0.1, (t - dernier) / 1000) : 0;
      dernier = t;
      for (var i = 0; i < bus.portes.length; i++) {
        var p = bus.portes[i];
        var but = p.ouverte ? 1 : 0;
        if (p.t !== but) {
          p.t += (but > p.t ? 1 : -1) * dt / 0.6;
          p.t = Math.max(0, Math.min(1, p.t));
          bus.appliquer(p);
        }
      }
      placerCamera();
      var l = cadre.clientWidth;
      if (l > 0 && l !== largeur) {
        largeur = l;
        renderer.setSize(largeur, hauteur, false);
        camera.aspect = largeur / hauteur;
        camera.updateProjectionMatrix();
      }
      renderer.render(scene, camera);
      window.requestAnimationFrame(boucle);
    }
    window.requestAnimationFrame(boucle);
    vues3d.push({
      hote: hote,
      detruire: function () {
        actif = false;
        renderer.dispose();
        if (renderer.forceContextLoss) renderer.forceContextLoss();
      }
    });
  }
  function ajouterSuivi(zone, row) {
    if (!row || !row.children || row.children.length < 3) return;
    var numero = texte(row.children[2]);
    if (!numero) return;
    var bits = numero.split(',');
    var cadre = document.createElement('div');
    cadre.className = 'suivi';
    var seen = {};
    var count = 0;
    for (var i = 0; i < bits.length; i++) {
      var brut = (bits[i] || '').replace(/^\s+|\s+$/g, '');
      var key = cleCommande(brut);
      if (!key || seen[key]) continue;
      seen[key] = true;
      var info = suivis[key];
      if (count > 0) {
        var sep = document.createElement('p');
        sep.textContent = '';
        cadre.appendChild(sep);
      }
      count++;
      if (!info) {
        var manque = document.createElement('p');
        manque.textContent = 'Aucune fiche Suivi commandes pour ' + brut + '.';
        cadre.appendChild(manque);
        continue;
      }
      var cols = colonnes(cadre);
      ligneSuivi(cols.gauche, 'Numéro de commande', info.numero);
      ligneSuivi(cols.gauche, 'VP', info.vp);
      ligneSuivi(cols.gauche, 'RMV', row.getAttribute('data-rmv'));
      ligneSuivi(cols.gauche, 'Affaire', info.affaire);
      ligneSuivi(cols.gauche, 'Client', info.client);
      ligneSuivi(cols.gauche, 'Modèle', info.modele);
      var vans = info.vans || [];
      var liste = [];
      for (var v = 0; v < vans.length; v++) {
        if (vans[v]) liste.push(vans[v]);
      }
      var titre = document.createElement('p');
      titre.textContent = vans.length + ' VAN : ' + liste.join(', ');
      cols.gauche.appendChild(titre);
      ajouterPlansCommande(cols.milieu, brut, info);
      // Vue 3D dans la 3e colonne du cadre Suivi, pour Pilot comme pour les onglets de ligne.
      if (window.PLANI_3D) {
        cols.droite.parentNode.className += ' avec-3d';
        ajouterVue3d(cols.droite);
      }
    }
    if (count) zone.appendChild(cadre);
  }
  function nouvelleTablePowerPoint(sansEntete) {
    var table = document.createElement('table');
    if (!sansEntete) {
      var head = document.createElement('thead');
      var headRow = document.createElement('tr');
      ['SOP', 'Auteur', 'Date modif'].forEach(function (label) {
        var th = document.createElement('th');
        th.textContent = label;
        headRow.appendChild(th);
      });
      head.appendChild(headRow);
      table.appendChild(head);
    }
    table.appendChild(document.createElement('tbody'));
    return table;
  }
  function ajouterLignesPowerPoint(body, dossiers) {
    var liste = dossiers || [];
    for (var d = 0; d < liste.length; d++) {
      var chemin = document.createElement('tr');
      chemin.className = 'dossier';
      var cheminCell = document.createElement('td');
      cheminCell.colSpan = 3;
      cheminCell.textContent = liste[d].dossier || '';
      chemin.appendChild(cheminCell);
      body.appendChild(chemin);
      var fichiers = liste[d].fichiers || [];
      for (var f = 0; f < fichiers.length; f++) {
        var ligne = document.createElement('tr');
        var nom = document.createElement('td');
        var lien = document.createElement('a');
        lien.textContent = fichiers[f].nom || '';
        var cheminFichier = fichiers[f].chemin || (String(liste[d].dossier || '').replace(/[\\\/]+$/, '') + '\\' + (fichiers[f].nom || ''));
        var cible = hrefFichier(cheminFichier);
        if (cible) lien.href = cible;
        nom.appendChild(lien);
        var auteur = document.createElement('td');
        auteur.textContent = fichiers[f].auteur || '';
        var dateModif = document.createElement('td');
        dateModif.className = 'date-modif';
        dateModif.textContent = fichiers[f].date || '';
        ligne.appendChild(nom);
        ligne.appendChild(auteur);
        ligne.appendChild(dateModif);
        body.appendChild(ligne);
      }
    }
  }
  var choixExplo = { ligne: '', poste: '' };
  var sopData = { periode: { depuis: 0, jusqua: 0 }, commandes: {} };
  var sopNode = document.getElementById('sop-data');
  if (sopNode) {
    try { sopData = JSON.parse(sopNode.textContent || '{}'); } catch (ignoreSop) {}
  }
  function sopDeCommande(numero) {
    var bits = String(numero || '').split(',');
    var trouve = false;
    var sansMethode = true;
    var lignes = [];
    for (var i = 0; i < bits.length; i++) {
      var entree = (sopData.commandes || {})[cleCommande(bits[i])];
      if (!entree) continue;
      trouve = true;
      if (!entree.sansMethode) sansMethode = false;
      var liste = entree.lignes || [];
      for (var l = 0; l < liste.length; l++) {
        var cible = null;
        for (var k = 0; k < lignes.length; k++) {
          if (lignes[k].ligne === liste[l].ligne) { cible = lignes[k]; break; }
        }
        if (!cible) { cible = { ligne: liste[l].ligne, postes: [] }; lignes.push(cible); }
        var postes = liste[l].postes || [];
        for (var p = 0; p < postes.length; p++) {
          var existe = false;
          for (var q = 0; q < cible.postes.length; q++) {
            if (cible.postes[q][0] === postes[p][0] && cible.postes[q][1] === postes[p][1]) { existe = true; break; }
          }
          if (!existe) cible.postes.push(postes[p]);
        }
      }
    }
    return { trouve: trouve, sansMethode: trouve && sansMethode, lignes: lignes };
  }
  function ajouterExplorateur(zone, row) {
    if (!row || !row.children || row.children.length < 3) return;
    var numero = texte(row.children[2]);
    if (!numero) return;
    var sop = sopDeCommande(numero);
    var cadre = document.createElement('div');
    cadre.className = 'explo';
    var titre = document.createElement('h3');
    titre.textContent = 'SOP par poste';
    cadre.appendChild(titre);
    var periode = sopData.periode || {};
    var message = '';
    if (!sop.trouve) message = 'SOP non relevées pour cette commande : Entrée EL hors de la période J - ' + (periode.depuis || 0) + ' à J + ' + (periode.jusqua || 0) + ' (réglable dans Maj_Plani).';
    else if (sop.sansMethode) message = 'Dossier méthode introuvable pour cette commande (VAN absent de la base commandes).';
    else if (!sop.lignes.length) message = 'Aucune SOP trouvée pour cette commande.';
    if (message) {
      var aucune = document.createElement('p');
      aucune.className = 'vide';
      aucune.textContent = message;
      cadre.appendChild(aucune);
      zone.appendChild(cadre);
      return;
    }
    var lignesCde = sop.lignes;
    var choix = document.createElement('div');
    choix.className = 'choix';
    var labelLigne = document.createElement('label');
    labelLigne.appendChild(document.createTextNode('Ligne '));
    var selLigne = document.createElement('select');
    var ligneVoulue = 0;
    for (var l = 0; l < lignesCde.length; l++) {
      var optLigne = document.createElement('option');
      optLigne.value = String(l);
      optLigne.textContent = lignesCde[l].ligne;
      selLigne.appendChild(optLigne);
      if (lignesCde[l].ligne === choixExplo.ligne) ligneVoulue = l;
    }
    selLigne.selectedIndex = ligneVoulue;
    labelLigne.appendChild(selLigne);
    var labelPoste = document.createElement('label');
    labelPoste.appendChild(document.createTextNode('Poste '));
    var selPoste = document.createElement('select');
    labelPoste.appendChild(selPoste);
    choix.appendChild(labelLigne);
    choix.appendChild(labelPoste);
    cadre.appendChild(choix);
    var resultat = document.createElement('div');
    resultat.className = 'explo-resultat';
    cadre.appendChild(resultat);
    function afficherResultat() {
      vider(resultat);
      var data = selPoste.options.length ? rapports[selPoste.value] : null;
      if (!data || !data.dossiers || !data.dossiers.length) {
        var vide = document.createElement('p');
        vide.className = 'vide';
        vide.textContent = 'Aucune SOP pour ce poste.';
        resultat.appendChild(vide);
        return;
      }
      var table = nouvelleTablePowerPoint(true);
      ajouterLignesPowerPoint(table.tBodies[0], data.dossiers);
      resultat.appendChild(table);
    }
    function remplirPostes() {
      while (selPoste.firstChild) selPoste.removeChild(selPoste.firstChild);
      var ligneChoisie = lignesCde[selLigne.selectedIndex];
      var voulu = -1;
      var postes = ligneChoisie ? ligneChoisie.postes : [];
      for (var c = 0; c < postes.length; c++) {
        var optPoste = document.createElement('option');
        optPoste.value = postes[c][1];
        optPoste.textContent = postes[c][0];
        selPoste.appendChild(optPoste);
        if (postes[c][0] === choixExplo.poste) voulu = c;
      }
      if (voulu >= 0) selPoste.selectedIndex = voulu;
      afficherResultat();
    }
    selLigne.addEventListener('change', function () {
      choixExplo.ligne = lignesCde[selLigne.selectedIndex].ligne;
      remplirPostes();
    });
    selPoste.addEventListener('change', function () {
      var option = selPoste.options[selPoste.selectedIndex];
      choixExplo.poste = option ? option.textContent : '';
      afficherResultat();
    });
    remplirPostes();
    zone.appendChild(cadre);
  }  function afficher(cell) {    var zone = zoneDe(cell);
    if (!zone) return;
    var index = baliser(cell);
    var row = cell.parentNode;
    if (!row.children || row.children.length < 4) {
      placeholder(zone);
      return;
    }
    vider(zone);
    var box = document.createElement('div');
    box.className = 'fiche';
    champ(box, 'Suiveur de marché', row.getAttribute('data-suiveur'));
    champ(box, 'RA BE', row.getAttribute('data-rabe'));
    champ(box, 'Assistant BE', row.getAttribute('data-assistant'));
    champ(box, 'RM Elec', row.getAttribute('data-rmelec'));
    zone.appendChild(box);
    if (index < 4) ajouterSuivi(zone, row);
    var filtreOuvertsActif = document.getElementById('filtre-ouverts');
    if (zone.id === 'rapport-PILOT' && !(filtreOuvertsActif && filtreOuvertsActif.checked)) ajouterExplorateur(zone, row);
    var data = rapports[cell.getAttribute('data-rapport')];
    if (!data || !data.dossiers || !data.dossiers.length) {
      if (index >= 5) {
        var vide = document.createElement('p');
        vide.className = 'vide';
        vide.textContent = 'Aucune SOP pour ce poste.';
        zone.appendChild(vide);
      }
      ajouterLiaisons(zone, row);
      return;
    }
    var table = nouvelleTablePowerPoint();
    ajouterLignesPowerPoint(table.tBodies[0], data.dossiers);
    zone.appendChild(table);
    ajouterLiaisons(zone, row);
  }
  function afficherPointsStats(cell) {
    var zone = document.getElementById('rapport-PILOT');
    if (!zone) return;
    var niv = cell.getAttribute('data-niv');
    var col = cell.getAttribute('data-col');
    var libelles = { qt: 'tous', proche: 'J-5 à J', passe: '< J' };
    var vus = {};
    var points = [];
    var lignesTable = document.querySelectorAll('#ligne-PILOT .grille tbody > tr');
    for (var i = 0; i < lignesTable.length; i++) {
      var ligne = lignesTable[i];
      if (!ligne.children || ligne.children.length < 3) continue;
      var numero = texte(ligne.children[2]);
      var key = cleCommande(numero);
      if (!key || vus[key]) continue;
      vus[key] = true;
      var liste = liaisons[key];
      if (!liste || !liste.length) continue;
      var ecartBrut = ligne.getAttribute('data-ecart');
      var ecart = (ecartBrut === null || ecartBrut === '') ? null : parseInt(ecartBrut, 10);
      for (var j = 0; j < liste.length; j++) {
        var pt = liste[j];
        var probleme = (pt.probleme || '').replace(/^\s+|\s+$/g, '');
        var sol = (pt.solution || '').replace(/^\s+|\s+$/g, '');
        var dres = (pt.dateResolution || '').replace(/^\s+|\s+$/g, '');
        if (!probleme || sol || dres) continue;
        if (niv !== 'TT' && String(pt.priorite) !== niv) continue;
        if (col === 'proche' && !(ecart !== null && ecart >= 0 && ecart <= 5)) continue;
        if (col === 'passe' && !(ecart !== null && ecart < 0)) continue;
        points.push({ commande: numero, point: pt });
      }
    }
    vider(zone);
    var titre = document.createElement('p');
    titre.className = 'vide';
    titre.textContent = 'Points BE ouverts - niveau ' + (niv === 'TT' ? 'tous' : niv) + ' - ' + libelles[col] + ' : ' + points.length;
    zone.appendChild(titre);
    if (!points.length) return;
    var table = document.createElement('table');
    table.className = 'liaison';
    var head = document.createElement('thead');
    var headRow = document.createElement('tr');
    ['Commande', 'N°', 'Date de la demande', 'J écoulés', 'Demandeur', 'Problème', 'Responsable'].forEach(function (label) {
      var th = document.createElement('th');
      th.textContent = label;
      headRow.appendChild(th);
    });
    head.appendChild(headRow);
    table.appendChild(head);
    var body = document.createElement('tbody');
    for (var r = 0; r < points.length; r++) {
      var item = points[r].point;
      var tr = document.createElement('tr');
      tr.className = 'sans-solution' + (item.priorite > 1 ? ' p' + item.priorite : '');
      var valeurs = [points[r].commande, item.niveau || '', item.dateDemande || '', joursEcoules(item.dateDemande), item.demandeur || '', item.probleme || '', item.responsable || ''];
      var classes = ['', 'niveau', 'date', 'date ecoules', 'demandeur', '', 'responsable'];
      for (var v = 0; v < valeurs.length; v++) {
        var td = document.createElement('td');
        if (classes[v]) td.className = classes[v];
        td.textContent = valeurs[v];
        if ((classes[v] || '').indexOf('ecoules') >= 0) marquerJoursEcoules(td);
        tr.appendChild(td);
      }
      body.appendChild(tr);
    }
    table.appendChild(body);
    zone.appendChild(table);
  }
  var derniereCellulePilot = null;
  var cellulesStats = document.querySelectorAll('table.pilot-stats td');
  for (var cs = 0; cs < cellulesStats.length; cs++) {
    cellulesStats[cs].addEventListener('click', function () {
      for (var z = 0; z < cellulesStats.length; z++) sans(cellulesStats[z], 'sel');
      this.className += (this.className ? ' ' : '') + 'sel';
      derniereCellulePilot = null;
      afficherPointsStats(this);
    });
  }  var cellules = document.querySelectorAll('td');
  for (var c = 0; c < cellules.length; c++) {
    if ((tableDe(cellules[c]).className || '').indexOf('pilot-stats') >= 0) continue;
    cellules[c].addEventListener('click', function () {
      if (zoneDe(this) && zoneDe(this).id === 'rapport-PILOT') derniereCellulePilot = this;
      afficher(this);
    });
  }
  function marquerHeuresProches() {
    var jour = document.querySelector('p.jour');
    var attendu = jour ? (jour.getAttribute('data-jour') || '') : '';
    var now = new Date();
    function deux(n) { return (n < 10 ? '0' : '') + n; }
    var aujourdhui = now.getFullYear() + '-' + deux(now.getMonth() + 1) + '-' + deux(now.getDate());
    var cells = document.querySelectorAll('td.heure');
    for (var i = 0; i < cells.length; i++) sans(cells[i], 'proche');
    if (!attendu || attendu !== aujourdhui) return;
    var minutes = now.getHours() * 60 + now.getMinutes();
    for (var c = 0; c < cells.length; c++) {
      var el = cells[c];
      var cls = el.className || '';
      if (cls.indexOf('veille') >= 0 || cls.indexOf('suivant') >= 0) continue;
      var brut = (el.textContent || '').replace(/^\s+|\s+$/g, '');
      var bits = brut.split(':');
      if (bits.length < 2) continue;
      var hh = parseInt(bits[0], 10);
      var mm = parseInt(bits[1], 10);
      if (isNaN(hh) || isNaN(mm)) continue;
      var ecart = (hh * 60 + mm) - minutes;
      if (ecart < 0) ecart = -ecart;
      if (ecart <= 30) el.className += (el.className ? ' ' : '') + 'proche';
    }
  }
  var filtreOuverts = document.getElementById('filtre-ouverts');
  function appliquerFiltresGrille() {
    var table = document.querySelector('#ligne-PILOT .grille table');
    if (!table) return;
    var inputs = table.querySelectorAll('thead input.filtre-col');
    var seulementOuverts = filtreOuverts && filtreOuverts.checked;
    var lignes = table.querySelectorAll('tbody > tr');
    for (var q = 0; q < lignes.length; q++) {
      var ligne = lignes[q];
      var masquer = false;
      if (seulementOuverts && (' ' + ligne.className + ' ').indexOf(' ouvert ') < 0) masquer = true;
      if (!masquer) {
        for (var i = 0; i < inputs.length; i++) {
          var voulu = String(inputs[i].value || '').replace(/^\s+|\s+$/g, '').toLowerCase();
          if (!voulu) continue;
          var col = parseInt(inputs[i].getAttribute('data-col'), 10);
          if (isNaN(col)) continue;
          var cell = ligne.children[col];
          var valeur = cell ? String(cell.textContent || '').toLowerCase() : '';
          if (valeur.indexOf(voulu) < 0) { masquer = true; break; }
        }
      }
      ligne.style.display = masquer ? 'none' : '';
    }
  }
  var panneauPilot = document.getElementById('ligne-PILOT');
  if (panneauPilot) {
    panneauPilot.addEventListener('input', function (ev) {
      var cible = ev.target || ev.srcElement;
      if (!cible || (cible.className || '').indexOf('filtre-col') < 0) return;
      var table = tableDe(cible);
      if (!table || (table.className || '').indexOf('pilot-stats') >= 0) return;
      appliquerFiltresGrille();
    });
    var corpsGrille = panneauPilot.querySelector('.grille tbody');
    if (corpsGrille && window.MutationObserver) {
      new MutationObserver(function () { appliquerFiltresGrille(); }).observe(corpsGrille, { childList: true });
    }
    appliquerFiltresGrille();
  }
  if (filtreOuverts) {
    filtreOuverts.addEventListener('change', function () {
      appliquerFiltresGrille();
      if (derniereCellulePilot && derniereCellulePilot.parentNode && derniereCellulePilot.parentNode.style.display !== 'none') afficher(derniereCellulePilot);
    });
  }
  var SAINTS_FR = [
    'Marie, Mère de Dieu|Basile|Geneviève|Odilon|Édouard|Mélaine|Raymond|Lucien|Alix|Guillaume|Paulin|Tatiana|Yvette|Nina|Rémi|Marcel|Roseline|Prisca|Marius|Sébastien|Agnès|Vincent|Barnard|François de Sales|Conversion de saint Paul|Paule|Angèle|Thomas d’Aquin|Gildas|Martine|Marcelle',
    'Ella|Présentation du Seigneur|Blaise|Véronique|Agathe|Gaston|Eugénie|Jacqueline|Apolline|Arnaud|Notre-Dame de Lourdes|Félix|Béatrice|Valentin|Claude|Julienne|Alexis|Bernadette|Gabin|Aimée|Pierre Damien|Isabelle|Lazare|Modeste|Roméo|Nestor|Honorine|Romain|Auguste',
    'Aubin|Charles le Bon|Guénolé|Casimir|Olive|Colette|Félicité|Jean de Dieu|Françoise|Vivien|Rosine|Justine|Rodrigue|Mathilde|Louise|Bénédicte|Patrick|Cyrille|Joseph|Herbert|Clémence|Léa|Victorien|Karine|Annonciation|Larissa|Habib|Gontran|Gladys|Amédée|Benjamin',
    'Hugues|Sandrine|Richard|Isidore|Irène|Marcellin|Jean-Baptiste de La Salle|Julie|Gautier|Fulbert|Stanislas|Jules|Ida|Maxime|Paterne|Benoît-Joseph|Anicet|Parfait|Emma|Odette|Anselme|Alexandre|Georges|Fidèle|Marc|Alida|Zita|Valérie|Catherine de Sienne|Robert',
    'Joseph travailleur|Boris|Philippe et Jacques|Sylvain|Judith|Prudence|Gisèle|Désiré|Pacôme|Solange|Estelle|Achille|Rolande|Matthias|Denise|Honoré|Pascal|Éric|Yves|Bernardin|Constantin|Émile|Didier|Donatien|Sophie|Béranger|Augustin|Germain|Aymar|Ferdinand|Visitation de la Vierge Marie',
    'Justin|Blandine|Kévin|Clotilde|Igor|Norbert|Gilbert|Médard|Diane|Landry|Barnabé|Guy|Antoine de Padoue|Élisée|Germaine|Jean-François Régis|Hervé|Léonce|Romuald|Silvère|Rodolphe|Alban|Audrey|Nativité de Jean-Baptiste|Prosper|Anthelme|Fernand|Irénée|Pierre et Paul|Martial',
    'Thierry|Martinien|Thomas|Florent|Antoine-Marie|Mariette|Raoul|Thibaut|Amandine|Ulrich|Benoît|Olivier|Henri et Joël|Camille|Donald|Notre-Dame du Mont-Carmel|Charlotte|Frédéric|Arsène|Marina|Victor|Marie-Madeleine|Brigitte|Christine|Jacques|Anne et Joachim|Nathalie|Samson|Marthe|Juliette|Ignace de Loyola',
    'Alphonse|Julien Eymard|Lydie|Jean-Marie Vianney|Abel|Transfiguration du Seigneur|Gaétan|Dominique|Amour|Laurent|Claire|Clarisse|Hippolyte|Evrard|Assomption de la Vierge Marie|Armel|Hyacinthe|Hélène|Jean Eudes|Bernard|Christophe|Fabrice|Rose de Lima|Barthélemy|Louis|Natacha|Monique|Augustin|Sabine|Fiacre|Aristide',
    'Gilles|Ingrid|Grégoire|Rosalie|Raïssa|Bertrand|Reine|Nativité de la Vierge Marie|Alain|Inès|Adelphe|Apollinaire|Aimé|La Croix glorieuse|Roland|Édith|Renaud|Nadège|Émilie|Davy|Matthieu|Maurice|Constant|Thècle|Hermann|Côme et Damien|Vincent de Paul|Venceslas|Michel|Jérôme',
    'Thérèse de l’Enfant-Jésus|Léger|Gérard|François d’Assise|Fleur|Bruno|Serge|Pélagie|Denis|Ghislain|Firmin|Wilfried|Géraud|Juste|Thérèse d’Avila|Edwige|Baudouin|Luc|René|Adeline|Céline|Élodie|Jean de Capistran|Florentin|Crépin|Dimitri|Émeline|Simon et Jude|Narcisse|Bienvenue|Quentin',
    'Toussaint|Défunts|Hubert|Charles|Sylvie|Bertille|Carine|Geoffroy|Théodore|Léon|Martin|Christian|Brice|Sidoine|Albert|Marguerite|Élisabeth|Aude|Tanguy|Edmond|Présentation de la Vierge Marie|Cécile|Clément|Flora|Catherine|Delphine|Séverin|Jacques de la Marche|Saturnin|André',
    'Florence|Viviane|François-Xavier|Barbara|Gérald|Nicolas|Ambroise|Immaculée Conception|Pierre Fourier|Romaric|Daniel|Jeanne-Françoise de Chantal|Lucie|Odile|Ninon|Alice|Gaël|Gatien|Urbain|Théophile|Pierre Canisius|Françoise-Xavière|Armand|Adèle|Noël (Nativité du Seigneur)|Étienne|Jean|Saints Innocents|David|Roger|Sylvestre'
  ];
  var MOIS_FR = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  var FETES_FIXES = {
    '1-1': 'Jour de l’an', '1-6': 'Épiphanie (jour des Rois)', '2-2': 'Chandeleur (jour des crêpes)', '2-14': 'Saint-Valentin',
    '5-1': 'Fête du Travail', '5-8': 'Victoire de 1945', '6-21': 'Fête de la musique', '7-14': 'Fête nationale',
    '8-15': 'Assomption', '11-1': 'Toussaint', '11-11': 'Armistice de 1918', '12-25': 'Noël', '12-31': 'Saint-Sylvestre'
  };
  function paques(annee) {
    var a = annee % 19, b = Math.floor(annee / 100), c = annee % 100;
    var d = Math.floor(b / 4), e = b % 4, f = Math.floor((b + 8) / 25), g = Math.floor((b - f + 1) / 3);
    var h = (19 * a + b - d - g + 15) % 30, i = Math.floor(c / 4), k = c % 4;
    var l = (32 + 2 * e + 2 * i - h - k) % 7, mm = Math.floor((a + 11 * h + 22 * l) / 451);
    var mois = Math.floor((h + l - 7 * mm + 114) / 31), jour = ((h + l - 7 * mm + 114) % 31) + 1;
    return Date.UTC(annee, mois - 1, jour);
  }
  function feteDuJour(y, m, d) {
    var fetes = [];
    if (FETES_FIXES[m + '-' + d]) fetes.push(FETES_FIXES[m + '-' + d]);
    var delta = Math.round((Date.UTC(y, m - 1, d) - paques(y)) / 86400000);
    var mobiles = { '-47': 'Mardi gras', '-46': 'Mercredi des Cendres', '-7': 'Dimanche des Rameaux', '-2': 'Vendredi saint', '0': 'Pâques', '1': 'Lundi de Pâques', '39': 'Ascension', '49': 'Pentecôte', '50': 'Lundi de Pentecôte' };
    if (mobiles[String(delta)]) fetes.push(mobiles[String(delta)]);
    return fetes.join(', ');
  }
  function jourJulienMidi(y, m, d) { return Date.UTC(y, m - 1, d, 12) / 86400000 + 2440587.5; }
  function jdVersDate(jd) { return new Date((jd - 2440587.5) * 86400000); }
  function heureParis(dt) {
    try { return dt.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit', timeZone: 'Europe/Paris' }); }
    catch (e) { return dt.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }); }
  }
  function soleilAnnonay(y, m, d) {
    var rad = Math.PI / 180, lat = 45.2394, lon = 4.6706;
    var n = Math.ceil(jourJulienMidi(y, m, d) - 2451545.0 + 0.0008);
    var js = n - lon / 360;
    var anom = (357.5291 + 0.98560028 * js) % 360;
    var centre = 1.9148 * Math.sin(anom * rad) + 0.02 * Math.sin(2 * anom * rad) + 0.0003 * Math.sin(3 * anom * rad);
    var lambda = (anom + centre + 180 + 102.9372) % 360;
    var jt = 2451545.0 + js + 0.0053 * Math.sin(anom * rad) - 0.0069 * Math.sin(2 * lambda * rad);
    var sinD = Math.sin(lambda * rad) * Math.sin(23.4397 * rad);
    var cosD = Math.cos(Math.asin(sinD));
    var cosW = (Math.sin(-0.833 * rad) - Math.sin(lat * rad) * sinD) / (Math.cos(lat * rad) * cosD);
    if (cosW < -1 || cosW > 1) return null;
    var w = Math.acos(cosW) / rad;
    return { lever: jdVersDate(jt - w / 360), coucher: jdVersDate(jt + w / 360), duree: (w / 180) * 86400 };
  }
  function dureeTexte(sec) {
    var min = Math.round(sec / 60);
    return Math.floor(min / 60) + ' h ' + ('0' + (min % 60)).slice(-2) + ' min';
  }
  function ecartTexte(sec) {
    var signe = sec < 0 ? '\u2212' : '+';
    var a = Math.abs(Math.round(sec));
    return signe + Math.floor(a / 60) + ' min ' + ('0' + (a % 60)).slice(-2) + ' s';
  }
  function luneDuJour(y, m, d) {
    var cycle = 29.530588853;
    var age = (jourJulienMidi(y, m, d) - 2451550.1) % cycle;
    if (age < 0) age += cycle;
    var eclairee = Math.round((1 - Math.cos(2 * Math.PI * age / cycle)) / 2 * 100);
    var noms = [[1.85, 'Nouvelle lune'], [5.54, 'Premier croissant'], [9.23, 'Premier quartier'], [12.92, 'Lune gibbeuse croissante'], [16.61, 'Pleine lune'], [20.3, 'Lune gibbeuse décroissante'], [23.99, 'Dernier quartier'], [27.68, 'Dernier croissant'], [99, 'Nouvelle lune']];
    var nom = '';
    for (var i = 0; i < noms.length; i++) { if (age < noms[i][0]) { nom = noms[i][1]; break; } }
    var icones = ['\uD83C\uDF11', '\uD83C\uDF12', '\uD83C\uDF13', '\uD83C\uDF14', '\uD83C\uDF15', '\uD83C\uDF16', '\uD83C\uDF17', '\uD83C\uDF18'];
    return icones[Math.floor(age / cycle * 8 + 0.5) % 8] + ' ' + nom + ' (environ ' + eclairee + ' % éclairée, âge ' + Math.floor(age) + ' j)';
  }
  function semaineIso(y, m, d) {
    var t = new Date(Date.UTC(y, m - 1, d));
    var jourSem = t.getUTCDay() || 7;
    t.setUTCDate(t.getUTCDate() + 4 - jourSem);
    var debut = Date.UTC(t.getUTCFullYear(), 0, 1);
    return Math.ceil(((t - debut) / 86400000 + 1) / 7);
  }
  function ephemeride(y, m, d) {
    var l = [];
    var saints = SAINTS_FR[m - 1].split('|');
    l.push('Saint du jour : ' + (saints[d - 1] || '?'));
    var fete = feteDuJour(y, m, d);
    if (fete) l.push('À noter : ' + fete);
    var veille = new Date(Date.UTC(y, m - 1, d - 1));
    var sol = soleilAnnonay(y, m, d);
    var solVeille = soleilAnnonay(veille.getUTCFullYear(), veille.getUTCMonth() + 1, veille.getUTCDate());
    if (sol) {
      l.push('Soleil à Annonay : lever ' + heureParis(sol.lever) + ', coucher ' + heureParis(sol.coucher));
      var duree = 'Durée du jour : ' + dureeTexte(sol.duree);
      if (solVeille) duree += ' (' + ecartTexte(sol.duree - solVeille.duree) + ' par rapport à la veille)';
      l.push(duree);
    }
    l.push('Lune : ' + luneDuJour(y, m, d));
    var debutAnnee = Date.UTC(y, 0, 0);
    var numero = Math.round((Date.UTC(y, m - 1, d) - debutAnnee) / 86400000);
    var total = (Date.UTC(y + 1, 0, 0) - debutAnnee) / 86400000;
    l.push('Semaine ' + semaineIso(y, m, d) + ' · jour ' + numero + ' sur ' + total + ' (il en reste ' + (total - numero) + ')');
    return l.join('\n');
  }
  var METEO_URL = 'https://api.open-meteo.com/v1/forecast?latitude=45.2394&longitude=4.6706&current=temperature_2m,relative_humidity_2m,apparent_temperature,is_day,precipitation,weather_code,wind_speed_10m,wind_direction_10m,wind_gusts_10m&daily=weather_code,temperature_2m_max,temperature_2m_min,precipitation_sum,precipitation_probability_max,wind_speed_10m_max&timezone=Europe%2FParis&forecast_days=1';
  function nb(x) { return String(Math.round(Number(x) * 10) / 10).replace('.', ','); }
  function codeMeteo(code) {
    var t = {
      0: ['clair', 'Ciel dégagé'], 1: ['peu', 'Plutôt dégagé'], 2: ['mi', 'Partiellement nuageux'], 3: ['gris', 'Ciel couvert'],
      45: ['brume', 'Brouillard'], 48: ['brume', 'Brouillard givrant'],
      51: ['averse', 'Bruine légère'], 53: ['averse', 'Bruine modérée'], 55: ['pluie', 'Bruine dense'], 56: ['pluie', 'Bruine verglaçante'], 57: ['pluie', 'Bruine verglaçante dense'],
      61: ['averse', 'Pluie faible'], 63: ['pluie', 'Pluie modérée'], 65: ['pluie', 'Pluie forte'], 66: ['pluie', 'Pluie verglaçante'], 67: ['pluie', 'Pluie verglaçante forte'],
      71: ['neige', 'Neige faible'], 73: ['neige', 'Neige modérée'], 75: ['neige', 'Neige forte'], 77: ['neige', 'Grains de neige'],
      80: ['averse', 'Averses faibles'], 81: ['pluie', 'Averses modérées'], 82: ['pluie', 'Averses violentes'], 85: ['neige', 'Averses de neige'], 86: ['neige', 'Fortes averses de neige'],
      95: ['orage', 'Orage'], 96: ['orage', 'Orage avec grêle'], 99: ['orage', 'Orage violent avec grêle']
    };
    return t[code] ? { k: t[code][0], t: t[code][1] } : { k: '', t: 'Temps inconnu' };
  }
  function svgMeteo(kind, jour) {
    var nuit = (jour === 0);
    var rad = Math.PI / 180;
    function soleil(cx, cy, r) {
      var s = '';
      for (var k = 0; k < 8; k++) {
        var a = k * 45 * rad;
        s += '<line x1="' + (cx + (r + 3) * Math.cos(a)).toFixed(1) + '" y1="' + (cy + (r + 3) * Math.sin(a)).toFixed(1) + '" x2="' + (cx + (r + 7) * Math.cos(a)).toFixed(1) + '" y2="' + (cy + (r + 7) * Math.sin(a)).toFixed(1) + '" stroke="#f5a300" stroke-width="2.6" stroke-linecap="round"/>';
      }
      return s + '<circle cx="' + cx + '" cy="' + cy + '" r="' + r + '" fill="#ffc933" stroke="#e8920a" stroke-width="2"/>';
    }
    function lune(tx, ty, sc) {
      return '<path transform="translate(' + tx + ' ' + ty + ') scale(' + sc + ')" d="M30 7a17 17 0 1 0 11 29A14 14 0 0 1 30 7z" fill="#ffd95a" stroke="#d9a100" stroke-width="2" stroke-linejoin="round"/>';
    }
    function nuage(fond, trait, tx, ty, sc) {
      return '<path transform="translate(' + tx + ' ' + ty + ') scale(' + sc + ')" d="M14 38a8 8 0 0 1 0-16a11 11 0 0 1 21-3a9 9 0 0 1 2 19z" fill="' + fond + '" stroke="' + trait + '" stroke-width="2.2" stroke-linejoin="round"/>';
    }
    var clair = '#f1f6fa', trait = '#5f7a8c', sombre = '#aebdc8';
    var gouttes = function (xs) {
      var s = '';
      for (var i = 0; i < xs.length; i++) s += '<line x1="' + xs[i] + '" y1="37" x2="' + (xs[i] - 2.5) + '" y2="44" stroke="#2f7fd1" stroke-width="3" stroke-linecap="round"/>';
      return s;
    };
    var s = '';
    if (kind === 'clair') s = nuit ? lune(0, 0, 1) : soleil(24, 24, 10);
    else if (kind === 'peu') s = (nuit ? lune(-2, -2, 0.9) : soleil(19, 18, 8)) + nuage(clair, trait, 11, 8, 0.8);
    else if (kind === 'mi') s = (nuit ? lune(-6, -6, 0.75) : soleil(17, 16, 7)) + nuage(clair, trait, 4, 4, 1);
    else if (kind === 'gris') s = nuage(sombre, trait, -8, -6, 0.85) + nuage(clair, trait, 2, 2, 1);
    else if (kind === 'brume') s = nuage(clair, trait, 0, -6, 1) + '<path d="M8 36h32M12 41.5h28M8 47h30" stroke="#8a9ba8" stroke-width="3" stroke-linecap="round"/>';
    else if (kind === 'averse') s = nuage(clair, trait, 0, -4, 1) + gouttes([19, 30]);
    else if (kind === 'pluie') s = nuage(sombre, trait, 0, -4, 1) + gouttes([16, 25, 34]);
    else if (kind === 'neige') s = nuage(clair, trait, 0, -4, 1) + '<circle cx="16" cy="41" r="2.6" fill="#fff" stroke="#4f95d0" stroke-width="1.6"/><circle cx="25" cy="45" r="2.6" fill="#fff" stroke="#4f95d0" stroke-width="1.6"/><circle cx="34" cy="41" r="2.6" fill="#fff" stroke="#4f95d0" stroke-width="1.6"/>';
    else if (kind === 'orage') s = nuage(sombre, trait, 0, -7, 1) + '<polygon points="26,28 18,40 24,40 21,49 33,34 27,34 30,28" fill="#ffc933" stroke="#e8920a" stroke-width="1.6" stroke-linejoin="round"/>';
    else return '\u2753';
    return '<svg viewBox="0 0 48 50" width="1.45em" height="1.5em" aria-hidden="true" focusable="false">' + s + '</svg>';
  }
  function cap(deg) {
    var pts = ['N', 'NE', 'E', 'SE', 'S', 'SO', 'O', 'NO'];
    return pts[Math.round(Number(deg) / 45) % 8];
  }
  function texteMeteo(data, horsLigne) {
    var c = data.current, j = data.daily || {};
    var heure = String(c.time || '').split('T')[1] || '';
    var code = codeMeteo(c.weather_code, c.is_day);
    var l = [];
    l.push('Météo à Annonay' + (heure ? ' (relevé de ' + heure.substring(0, 5) + ')' : ''));
    l.push(code.t + ', ' + nb(c.temperature_2m) + ' °C' + (c.apparent_temperature !== undefined && c.apparent_temperature !== null ? ' (ressenti ' + nb(c.apparent_temperature) + ' °C)' : ''));
    if (j.temperature_2m_min && j.temperature_2m_max) l.push('Aujourd’hui : mini ' + nb(j.temperature_2m_min[0]) + ' °C, maxi ' + nb(j.temperature_2m_max[0]) + ' °C');
    var vent = 'Vent : ' + Math.round(c.wind_speed_10m) + ' km/h de ' + cap(c.wind_direction_10m);
    if (c.wind_gusts_10m !== undefined && c.wind_gusts_10m !== null) vent += ' (rafales ' + Math.round(c.wind_gusts_10m) + ' km/h)';
    if (j.wind_speed_10m_max) vent += ', maxi du jour ' + Math.round(j.wind_speed_10m_max[0]) + ' km/h';
    l.push(vent);
    l.push('Humidité : ' + Math.round(c.relative_humidity_2m) + ' %');
    var pluie = 'Précipitations : ' + nb(c.precipitation) + ' mm en ce moment';
    if (j.precipitation_sum) pluie += ', cumul du jour ' + nb(j.precipitation_sum[0]) + ' mm';
    if (j.precipitation_probability_max) pluie += ' (probabilité ' + Math.round(j.precipitation_probability_max[0]) + ' %)';
    l.push(pluie);
    l.push(horsLigne ? 'Données enregistrées à la génération de la page (connexion indisponible).' : 'Source : Open-Meteo. Clic : actualiser.');
    return l.join('\n');
  }
  function rendreMeteo(span, data, horsLigne) {
    if (!data || !data.current) {
      span.textContent = '\u2753';
      span.title = 'Météo à Annonay indisponible (pas de connexion). Clic : réessayer.';
      return;
    }
    span.innerHTML = svgMeteo(codeMeteo(data.current.weather_code).k, data.current.is_day);
    span.title = texteMeteo(data, horsLigne);
  }
  function lireMeteoEmbarquee() {
    var el = document.getElementById('meteo-data');
    if (!el) return null;
    try { return JSON.parse(el.textContent); } catch (e) { return null; }
  }
  function actualiserMeteo(span, donneesSecours) {
    if (!window.fetch) return;
    var abandon = false;
    var minuterie = setTimeout(function () { abandon = true; }, 8000);
    fetch(METEO_URL).then(function (r) {
      if (!r.ok) throw new Error('http');
      return r.json();
    }).then(function (data) {
      clearTimeout(minuterie);
      if (!abandon && data && data.current) rendreMeteo(span, data, false);
    }).catch(function () {
      clearTimeout(minuterie);
    });
  }
  function svgGalette() {
    var s = '<svg viewBox="0 0 64 64" width="1.15em" height="1.15em" aria-hidden="true" focusable="false">';
    s += '<defs><radialGradient id="gal-or" cx="45%" cy="38%" r="65%"><stop offset="0" stop-color="#f7d27a"/><stop offset="0.7" stop-color="#e4a63c"/><stop offset="1" stop-color="#c47f1f"/></radialGradient></defs>';
    for (var k = 0; k < 20; k++) {
      var a = k * Math.PI / 10;
      s += '<circle cx="' + (32 + 27 * Math.cos(a)).toFixed(2) + '" cy="' + (32 + 27 * Math.sin(a)).toFixed(2) + '" r="4.6" fill="#d89a35"/>';
    }
    s += '<circle cx="32" cy="32" r="28" fill="url(#gal-or)" stroke="#a8661a" stroke-width="1.2"/>';
    s += '<circle cx="32" cy="32" r="22.5" fill="none" stroke="#b8741f" stroke-width="1" stroke-dasharray="2.2 2.2"/>';
    for (var j = 0; j < 8; j++) {
      s += '<path d="M32 32 Q41 23 32 10" fill="none" stroke="#a8661a" stroke-width="1.6" stroke-linecap="round" transform="rotate(' + (j * 45) + ' 32 32)"/>';
    }
    s += '<circle cx="32" cy="32" r="3" fill="#a8661a"/>';
    s += '<ellipse cx="23" cy="20" rx="9" ry="4" fill="#fff" opacity="0.28" transform="rotate(-35 23 20)"/>';
    return s + '</svg>';
  }
  function svgCouronne() {
    return '<svg class="couronne" viewBox="0 0 40 30" aria-hidden="true" focusable="false">' +
      '<path d="M3 26 L6 8 L14 17 L20 4 L26 17 L34 8 L37 26 Z" fill="#f6c933" stroke="#b8860b" stroke-width="1.5" stroke-linejoin="round"/>' +
      '<rect x="3" y="24" width="34" height="4" rx="1.5" fill="#e0a812" stroke="#b8860b" stroke-width="1.2"/>' +
      '<circle cx="6" cy="7" r="2.2" fill="#d6336c"/><circle cx="20" cy="3.5" r="2.4" fill="#2f9e44"/><circle cx="34" cy="7" r="2.2" fill="#228be6"/><circle cx="20" cy="21" r="2" fill="#d6336c"/></svg>';
  }
  var LAIUS_GALETTE = [
    'La galette des rois',
    'On la partage à l’Épiphanie (6 janvier, fêtée le premier dimanche de janvier) et tout au long du mois.',
    'Elle cache une fève : celui qui la trouve est sacré roi (ou reine), coiffe la couronne et choisit son conjoint royal.',
    'Frangipane feuilletée dans le nord de la France, brioche des rois aux fruits confits dans le sud.',
    'Le plus jeune, caché sous la table, désigne qui reçoit chaque part : ainsi personne ne triche.',
    'Clic : la couronne apparaît !'
  ].join('\n');
  function decorerEntete() {
    var titre = document.querySelector('h1');
    if (!titre) return;
    var jour = document.querySelector('p.jour');
    if (jour) {
      var morceaux = String(jour.getAttribute('data-jour') || '').split('-');
      if (morceaux.length === 3) jour.title = ephemeride(Number(morceaux[0]), Number(morceaux[1]), Number(morceaux[2]));
    }
    var now = new Date();
    var periode = (now.getMonth() === 11 && now.getDate() >= 26) || now.getMonth() === 0;
    if (window.location.search.indexOf('galette=0') >= 0) periode = false;
    if (window.location.search.indexOf('galette=1') >= 0) periode = true;
    if (periode && !titre.querySelector('.galette')) {
      var galette = document.createElement('span');
      galette.className = 'galette';
      galette.title = LAIUS_GALETTE;
      galette.innerHTML = svgGalette();
      galette.addEventListener('click', function (ev) {
        if (ev.stopPropagation) ev.stopPropagation();
        var anciennes = galette.querySelectorAll('.couronne');
        for (var i = anciennes.length - 1; i >= 0; i--) galette.removeChild(anciennes[i]);
        var holder = document.createElement('span');
        holder.innerHTML = svgCouronne();
        var couronne = holder.firstChild;
        galette.appendChild(couronne);
        var retirer = function () { if (couronne.parentNode) couronne.parentNode.removeChild(couronne); };
        couronne.addEventListener('animationend', retirer);
        setTimeout(retirer, 3200);
      });
      titre.insertBefore(galette, titre.firstChild);
    }
    if (!titre.querySelector('.meteo')) {
      var meteo = document.createElement('span');
      meteo.className = 'meteo';
      var embarquee = lireMeteoEmbarquee();
      rendreMeteo(meteo, embarquee, true);
      meteo.addEventListener('click', function (ev) {
        if (ev.stopPropagation) ev.stopPropagation();
        actualiserMeteo(meteo, embarquee);
      });
      titre.appendChild(meteo);
      actualiserMeteo(meteo, embarquee);
      setInterval(function () { actualiserMeteo(meteo, embarquee); }, 1800000);
    }
  }
  decorerEntete();
  ajusterCadres();
  marquerHeuresProches();
  window.addEventListener('resize', ajusterCadres);
})();
</script>
</body>
</html>
"@
    return $html
}

function Get-PlaniLiaisonSheetEntryName {
    param($Zip)

    $workbookEntry = $Zip.GetEntry('xl/workbook.xml')
    $relsEntry = $Zip.GetEntry('xl/_rels/workbook.xml.rels')
    if ($null -eq $workbookEntry -or $null -eq $relsEntry) {
        throw 'Classeur de liaison illisible.'
    }
    $workbook = New-Object System.Xml.XmlDocument
    $rels = New-Object System.Xml.XmlDocument
    $reader = New-Object System.IO.StreamReader($workbookEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $workbook.LoadXml($reader.ReadToEnd()) } finally { $reader.Dispose() }
    $reader = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
    try { $rels.LoadXml($reader.ReadToEnd()) } finally { $reader.Dispose() }

    $ns = New-Object System.Xml.XmlNamespaceManager($workbook.NameTable)
    $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $sheet = $null
    foreach ($node in @($workbook.SelectNodes('//m:sheet', $ns))) {
        $name = [string]$node.GetAttribute('name')
        if ($name.Trim().Equals('Q & A', [System.StringComparison]::OrdinalIgnoreCase)) {
            $sheet = $node
            break
        }
    }
    if ($null -eq $sheet) {
        throw 'Feuille Q & A introuvable.'
    }
    $relId = $sheet.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
    $relNs = New-Object System.Xml.XmlNamespaceManager($rels.NameTable)
    $relNs.AddNamespace('pr', 'http://schemas.openxmlformats.org/package/2006/relationships')
    $rel = $rels.SelectSingleNode("//pr:Relationship[@Id='$relId']", $relNs)
    if ($null -eq $rel) {
        throw 'Feuille Q & A introuvable dans le classeur.'
    }
    $target = ([string]$rel.GetAttribute('Target')).Replace('\', '/').TrimStart('/')
    if ($target.StartsWith('xl/')) {
        return $target
    }
    return ('xl/' + $target)
}

function ConvertTo-PlaniLiaisonDateText {
    param([AllowNull()][string]$Text)

    $value = ([string]$Text).Trim()
    if ([string]::IsNullOrWhiteSpace($value)) { return '' }
    $date = ConvertTo-PlaniExcelDate $value
    if ($date -is [datetime]) {
        return $date.ToString('dd/MM/yyyy')
    }
    $culture = [cultureinfo]::GetCultureInfo('fr-FR')
    $parsed = [datetime]::MinValue
    foreach ($format in @('dd/MM/yyyy', 'd/M/yyyy', 'dd/MM/yyyy HH:mm', 'dd/MM/yyyy HH:mm:ss', 'yyyy-MM-dd')) {
        if ([datetime]::TryParseExact($value, $format, $culture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)) {
            return $parsed.ToString('dd/MM/yyyy')
        }
    }
    return $value
}

function ConvertTo-PlaniOpenLevel {
    # Colonne M du tableau de liaison : 1 (rouge), 2 (orange), 3 (jaune). Vide ou autre : 1 (rouge).
    param([AllowNull()]$Value)

    $text = ([string]$Value).Trim()
    $match = [regex]::Match($text, '^(?<n>[123])(?:[\.,]0+)?$')
    if ($match.Success) {
        return [int]$match.Groups['n'].Value
    }
    return 1
}

function Get-PlaniOpenRowClass {
    param([int]$Level)

    if ($Level -eq 2) { return ' class="ouvert ouvert-2"' }
    if ($Level -ge 3) { return ' class="ouvert ouvert-3"' }
    return ' class="ouvert"'
}

function Add-PlaniLiaisonPoint {
    param(
        [AllowNull()][string]$Order,
        [AllowNull()][string]$Problem,
        [AllowNull()][string]$Solution,
        [AllowNull()][string]$Demandeur,
        [AllowNull()][string]$DateDemande = '',
        [AllowNull()][string]$Responsable = '',
        [AllowNull()][string]$DateResolution = '',
        [AllowNull()][string]$Priorite = '',
        $Map,
        $Items
    )

    $problemText = ([string]$Problem).Trim()
    $solutionText = ([string]$Solution).Trim()
    $demandeurText = ([string]$Demandeur).Trim()
    $dateDemandeText = ConvertTo-PlaniLiaisonDateText $DateDemande
    $responsableText = ([string]$Responsable).Trim()
    $dateResolutionText = ConvertTo-PlaniLiaisonDateText $DateResolution
    $prioriteNumber = ConvertTo-PlaniOpenLevel $Priorite
    $niveauText = ([string]$Priorite).Trim()
    if ($niveauText -match '^(?<n>\d+)[\.,]0+$') { $niveauText = $Matches['n'] }
    if ([string]::IsNullOrWhiteSpace($problemText) -and [string]::IsNullOrWhiteSpace($solutionText)) {
        return 0
    }
    $added = 0
    $seen = @{}
    $orderMatches = [regex]::Matches([string]$Order, '(?i)(?<!\d)\d{6,}(?:SA)?(?!\d)')
    if ($orderMatches.Count -gt 8) {
        return 0
    }
    if ($demandeurText.Length -gt 120) {
        $demandeurText = ''
    }
    if ($responsableText.Length -gt 120) {
        $responsableText = ''
    }
    foreach ($match in $orderMatches) {
        $token = $match.Value.ToUpperInvariant()
        if ($seen.ContainsKey($token)) { continue }
        $seen[$token] = $true
        $key = ConvertTo-PlaniCommandeKey $token
        if ([string]::IsNullOrWhiteSpace($key) -or $key -notmatch '\d') { continue }
        if (-not $Items.ContainsKey($key)) {
            $Items[$key] = New-Object System.Collections.Generic.List[object]
        }
        $list = $Items[$key]
        $duplicate = $false
        foreach ($existing in $list) {
            if ($null -eq $existing) { continue }
            if ([string]$existing.Probleme -eq $problemText -and [string]$existing.Solution -eq $solutionText -and [string]$existing.Demandeur -eq $demandeurText -and [string]$existing.DateDemande -eq $dateDemandeText -and [string]$existing.Responsable -eq $responsableText -and [string]$existing.DateResolution -eq $dateResolutionText) {
                $duplicate = $true
                break
            }
        }
        if ($duplicate) { continue }
        [void]$list.Add([pscustomobject]@{
            Numero         = $token
            DateDemande    = $dateDemandeText
            Demandeur      = $demandeurText
            Probleme       = $problemText
            Responsable    = $responsableText
            DateResolution = $dateResolutionText
            Solution       = $solutionText
            Priorite       = $prioriteNumber
            Niveau         = $niveauText
        })
        if (-not [string]::IsNullOrWhiteSpace($problemText) -and [string]::IsNullOrWhiteSpace($solutionText) -and [string]::IsNullOrWhiteSpace($dateResolutionText)) {
            # niveau de la demande (colonne M : 1 rouge, 2 orange, 3 jaune) ; le plus urgent l'emporte
            if (-not $Map.ContainsKey($key) -or [int]$Map[$key] -gt $prioriteNumber) {
                $Map[$key] = $prioriteNumber
            }
        }
        $added++
    }
    return $added
}

function Test-PlaniOpenXmlFile {
    param([string]$Path)

    if ([string]::IsNullOrWhiteSpace($Path) -or -not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        return $false
    }
    $zip = $null
    try {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
        return ($null -ne $zip.GetEntry('[Content_Types].xml'))
    }
    catch {
        return $false
    }
    finally {
        if ($null -ne $zip) { $zip.Dispose() }
    }
}

function Add-PlaniLiaisonRowsFromFile {
    param(
        [string]$Path,
        $Map,
        $Items
    )

    $temp = Join-Path ([System.IO.Path]::GetTempPath()) ('plani_liaison_' + [guid]::NewGuid().ToString('n') + [System.IO.Path]::GetExtension($Path))
    $inputStream = [System.IO.File]::Open($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
    try {
        $outputStream = [System.IO.File]::Create($temp)
        try { $inputStream.CopyTo($outputStream) }
        finally { $outputStream.Dispose() }
    }
    finally { $inputStream.Dispose() }

    $zip = [System.IO.Compression.ZipFile]::OpenRead($temp)
    try {
        $shared = @(Get-PlaniSharedStrings -Zip $zip)
        $sheetName = Get-PlaniLiaisonSheetEntryName -Zip $zip
        $sheetEntry = $zip.GetEntry($sheetName)
        if ($null -eq $sheetEntry) {
            throw 'Feuille Q & A introuvable.'
        }
        $doc = New-Object System.Xml.XmlDocument
        $reader = New-Object System.IO.StreamReader($sheetEntry.Open(), [System.Text.Encoding]::UTF8)
        try { $doc.LoadXml($reader.ReadToEnd()) }
        finally { $reader.Dispose() }
    }
    finally {
        $zip.Dispose()
        Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }

    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable)
    $ns.AddNamespace('m', 'http://schemas.openxmlformats.org/spreadsheetml/2006/main')
    $kept = 0
    foreach ($rowNode in @($doc.SelectNodes('//m:sheetData/m:row', $ns))) {
        $order = ''
        $problem = ''
        $solution = ''
        $demandeur = ''
        $dateDemande = ''
        $responsable = ''
        $dateResolution = ''
        $priorite = ''
        foreach ($cell in @($rowNode.SelectNodes('m:c', $ns))) {
            $column = Get-PlaniColumnIndex -CellRef ([string]$cell.GetAttribute('r'))
            if ($column -ne 1 -and $column -ne 2 -and $column -ne 9 -and $column -ne 11 -and $column -ne 13 -and $column -ne 14 -and $column -ne 15 -and $column -ne 18) { continue }
            $type = [string]$cell.GetAttribute('t')
            $valueNode = $cell.SelectSingleNode('m:v', $ns)
            $raw = ''
            if ($null -ne $valueNode) { $raw = [string]$valueNode.InnerText }
            $text = $raw
            if ($type -eq 's') {
                $index = 0
                if ([int]::TryParse($raw, [ref]$index) -and $index -ge 0 -and $index -lt @($shared).Count) {
                    $text = [string]$shared[$index]
                }
            }
            elseif ($type -eq 'inlineStr') {
                $inline = $cell.SelectSingleNode('m:is', $ns)
                if ($null -ne $inline) { $text = [string]$inline.InnerText }
            }
            $text = $text.Trim()
            if ($column -eq 1) { $dateDemande = $text }
            elseif ($column -eq 2) { $order = $text }
            elseif ($column -eq 9) { $problem = $text }
            elseif ($column -eq 11) { $demandeur = $text }
            elseif ($column -eq 13) { $priorite = $text }
            elseif ($column -eq 14) { $responsable = $text }
            elseif ($column -eq 15) { $dateResolution = $text }
            elseif ($column -eq 18) { $solution = $text }
        }
        $kept += Add-PlaniLiaisonPoint -Order $order -Problem $problem -Solution $solution -Demandeur $demandeur -DateDemande $dateDemande -Responsable $responsable -DateResolution $dateResolution -Priorite $priorite -Map $Map -Items $Items
        if ($kept -ge 20000) { break }
    }
}

function Get-PlaniOpenCommandes {
    param($Config)

    $map = @{}
    $items = @{}
    $path = ''
    if ($null -ne $Config -and $Config.ContainsKey('LiaisonPath') -and $null -ne $Config.LiaisonPath) {
        $path = ([string]$Config.LiaisonPath).Trim()
    }
    if ([string]::IsNullOrWhiteSpace($path)) {
        Write-PlaniLog -Text 'Point Q & A non indiqué : aucune ligne en rouge.' -ColorName 'Gold'
        return (New-PlaniLiaisonResult -Open $map -Items $items)
    }
    if ($path -notmatch '^(?i)https?://' -and -not (Test-Path -LiteralPath $path -PathType Leaf)) {
        Write-PlaniLog -Text ('AVERTISSEMENT : fichier Point Q & A introuvable : ' + $path) -ColorName 'Gold'
        return (New-PlaniLiaisonResult -Open $map -Items $items)
    }
    $packageRead = $false
    $localPath = $path -notmatch '^(?i)https?://'
    if ($localPath -and (Test-PlaniOpenXmlFile -Path $path)) {
        try {
            Add-PlaniLiaisonRowsFromFile -Path $path -Map $map -Items $items
            $packageRead = $true
        }
        catch {
            Write-PlaniLog -Text ('AVERTISSEMENT : tableau de liaison illisible en OpenXML, lecture Excel : ' + $_.Exception.Message) -ColorName 'Gold'
            $map = @{}
            $items = @{}
        }
    }
    elseif ($localPath) {
        Write-PlaniLog -Text 'Point Q & A : le fichier n''est pas un classeur OpenXML, lecture par Excel.' -ColorName 'Gold'
    }
    if ($packageRead) {
        $itemCount = 0
        foreach ($itemKey in @($items.Keys)) {
            $itemCount += $items[$itemKey].Count
        }
        $result = New-PlaniLiaisonResult -Open $map -Items $items
        $script:PlaniLastLiaison = $result
        Write-PlaniLog -Text ('Point Q & A : ' + $itemCount + ', dont ' + $map.Count + ' ouvert(s), ' + $items.Count + ' commande(s)') -ColorName 'Green'
        return $result
    }

    $reader = {
        param([string]$Url)
        $ErrorActionPreference = 'Stop'
        Set-StrictMode -Off
        function Convert-LiaisonCellText {
            param($Value)
            if ($null -eq $Value -or $Value -is [System.Array]) { return '' }
            if ($Value -is [double] -or $Value -is [float] -or $Value -is [decimal] -or $Value -is [int] -or $Value -is [long]) {
                return ([double]$Value).ToString('0', [cultureinfo]::InvariantCulture)
            }
            return ([string]$Value).Trim()
        }
        function Get-LiaisonOpenCandidates {
            param([string]$Address)
            $list = New-Object System.Collections.Generic.List[string]
            $trimmed = ([string]$Address).Trim()
            if (-not [string]::IsNullOrWhiteSpace($trimmed)) {
                [void]$list.Add($trimmed)
            }
            try { $uri = [Uri]$trimmed } catch { $uri = $null }
            if ($null -ne $uri -and $uri.AbsolutePath -match '(?i)^/:x:/r/(.+)$') {
                $direct = $uri.Scheme + '://' + $uri.Host + '/' + [Uri]::UnescapeDataString($Matches[1])
                if (-not $list.Contains($direct)) {
                    [void]$list.Add($direct)
                }
            }
            return @($list.ToArray())
        }
        function Get-LiaisonColumnLetter {
            param([int]$Column)
            $value = $Column
            $letters = ''
            while ($value -gt 0) {
                $value--
                $letters = ([char](65 + ($value % 26))) + $letters
                $value = [int][Math]::Floor($value / 26)
            }
            return $letters
        }
        function Read-LiaisonCellText {
            param($Worksheet, [int]$Row, [int]$Column)
            try {
                return (Convert-LiaisonCellText $Worksheet.Cells.Item($Row, $Column).Value2)
            }
            catch {
                try { return (([string]$Worksheet.Cells.Item($Row, $Column).Text).Trim()) } catch { return '' }
            }
        }
        function Read-LiaisonColumnChunk {
            param($Worksheet, [int]$Column, [int]$StartRow, [int]$EndRow)
            $list = New-Object System.Collections.Generic.List[string]
            $count = $EndRow - $StartRow + 1
            if ($count -lt 1) { return @() }
            if ($count -eq 1) {
                return @((Read-LiaisonCellText -Worksheet $Worksheet -Row $StartRow -Column $Column))
            }
            $data = $null
            $failed = 0
            try {
                $address = '{0}{1}:{0}{2}' -f (Get-LiaisonColumnLetter $Column), $StartRow, $EndRow
                $data = $Worksheet.Range($address).Value2
            }
            catch {
                $data = $null
            }
            if ($data -is [System.Array]) {
                for ($offset = 0; $offset -lt $count; $offset++) {
                    $item = $null
                    $index = $offset + 1
                    try {
                        if ($data.Rank -ge 2) { $item = $data.GetValue($index, 1) }
                        else { $item = $data.GetValue($index - 1) }
                    }
                    catch {
                        $failed++
                        $item = $null
                    }
                    if ($item -is [System.Array]) {
                        $failed++
                        $item = $null
                    }
                    [void]$list.Add((Convert-LiaisonCellText $item))
                }
            }
            $trust = ($failed -eq 0 -and $list.Count -eq $count)
            if ($trust) {
                $samples = @(0)
                if ($count -gt 2) { $samples += 1 }
                if ($count -gt 20) { $samples += 19 }
                foreach ($sample in $samples) {
                    $direct = Read-LiaisonCellText -Worksheet $Worksheet -Row ($StartRow + $sample) -Column $Column
                    if (([string]$list[$sample]) -ne $direct) {
                        $trust = $false
                        break
                    }
                }
            }
            if ($trust) { return @($list.ToArray()) }
            [void]$list.Clear()
            for ($row = $StartRow; $row -le $EndRow; $row++) {
                [void]$list.Add((Read-LiaisonCellText -Worksheet $Worksheet -Row $row -Column $Column))
            }
            return @($list.ToArray())
        }
        function Get-LiaisonColumnText {
            param($Worksheet, [int]$Column, [int]$StartRow, [int]$EndRow)
            $all = New-Object System.Collections.Generic.List[string]
            if ($EndRow -lt $StartRow -or $StartRow -lt 1) { return @() }
            $row = $StartRow
            while ($row -le $EndRow) {
                $chunkEnd = [Math]::Min($row + 199, $EndRow)
                foreach ($value in @(Read-LiaisonColumnChunk -Worksheet $Worksheet -Column $Column -StartRow $row -EndRow $chunkEnd)) {
                    [void]$all.Add([string]$value)
                }
                $row = $chunkEnd + 1
            }
            return @($all.ToArray())
        }

        function Test-LiaisonRetry {
            param([string]$Message)
            return $Message -match '80010001|80020005|RPC_E_CALL_REJECTED|rejet|types des arguments'
        }
        function Open-ServerWorkbookReadOnly {
            param($Application, [string]$FilePath)
            $countBefore = 0
            try { $countBefore = [int]$Application.Workbooks.Count } catch { $countBefore = 0 }
            $workbooks = $Application.Workbooks
            $missing = [Type]::Missing
            $opened = $null
            $openError = 'Ouverture impossible.'
            foreach ($argList in @(
                [object[]]@($FilePath, [int]0, $true, $missing, $missing, $missing, $true),
                [object[]]@($FilePath, [int]0, $true)
            )) {
                try {
                    $opened = $workbooks.GetType().InvokeMember(
                        'Open',
                        [Reflection.BindingFlags]::InvokeMethod,
                        $null,
                        $workbooks,
                        $argList)
                    break
                }
                catch {
                    $openError = $_.Exception.Message
                    $opened = $null
                }
            }
            if ($null -eq $opened) {
                throw $openError
            }
            $created = $true
            try { $created = ([int]$Application.Workbooks.Count) -gt $countBefore } catch { $created = $true }
            if ($created) {
                $isReadOnly = $false
                try { $isReadOnly = [bool]$opened.ReadOnly } catch { $isReadOnly = $false }
                if (-not $isReadOnly) {
                    try { $opened.ChangeFileAccess(3) | Out-Null } catch { }
                    try { $isReadOnly = [bool]$opened.ReadOnly } catch { $isReadOnly = $false }
                }
                if (-not $isReadOnly) {
                    try {
                        $opened.GetType().InvokeMember('Close', [Reflection.BindingFlags]::InvokeMethod, $null, $opened, ([object[]]@($false))) | Out-Null
                    }
                    catch {
                        try { $opened.Close($false) | Out-Null } catch { }
                    }
                    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($opened) } catch { }
                    throw 'Ouverture en lecture seule refusee.'
                }
            }
            return [pscustomobject]@{ Workbook = $opened; Created = $created }
        }
        function Close-ServerWorkbook {
            param($Workbook, [bool]$Created)
            if ($null -eq $Workbook) { return }
            if ($Created) {
                try {
                    $Workbook.GetType().InvokeMember('Close', [Reflection.BindingFlags]::InvokeMethod, $null, $Workbook, ([object[]]@($false))) | Out-Null
                }
                catch {
                    try { $Workbook.Close($false) | Out-Null } catch { }
                }
            }
            try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($Workbook) } catch { }
        }

        $excel = $null
        $workbook = $null
        $sheet = $null
        $workbookCreated = $false
        $started = $false
        $previousAlerts = $true
        $attempt = 0
        try {
        while ($attempt -lt 5) {
            $attempt++
        try {
            if ($null -eq $excel) {
                try {
                    $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
                }
                catch {
                    try {
                        $excel = New-Object -ComObject Excel.Application
                        $started = $true
                        $excel.Visible = $false
                    }
                    catch {
                        Start-Sleep -Milliseconds 400
                        $excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
                    }
                }
            }
            try { $previousAlerts = $excel.DisplayAlerts } catch { $previousAlerts = $true }
            $excel.DisplayAlerts = $false
            try { $excel.AskToUpdateLinks = $false } catch { }
            try { $excel.AutomationSecurity = 3 } catch { }
            $openedInfo = $null
            $lastError = 'Ouverture impossible.'
            foreach ($candidate in @(Get-LiaisonOpenCandidates $Url)) {
                try {
                    $openedInfo = Open-ServerWorkbookReadOnly -Application $excel -FilePath $candidate
                    break
                }
                catch {
                    $lastError = $_.Exception.Message
                }
            }
            if ($null -eq $openedInfo) {
                throw $lastError
            }
            $workbook = $openedInfo.Workbook
            $workbookCreated = [bool]$openedInfo.Created
            $sheet = $null
            foreach ($candidate in @($workbook.Worksheets)) {
                if ([string]$candidate.Name -eq 'Q & A') {
                    $sheet = $candidate
                    break
                }
            }
            if ($null -eq $sheet) {
                foreach ($candidate in @($workbook.Worksheets)) {
                    if ([string]$candidate.Name.Trim().Equals('Q & A', [System.StringComparison]::OrdinalIgnoreCase)) {
                        $sheet = $candidate
                        break
                    }
                }
            }
            if ($null -eq $sheet) {
                throw 'Feuille Q & A introuvable.'
            }
            if ($started) {
                try { [void]$sheet.Activate() } catch { }
            }
            # Lecture des cellules comme l'application de test : derniere ligne de
            # chaque colonne (End xlUp), puis les valeurs de la colonne. Aucune copie
            # SaveCopyAs : celle de ce classeur n'est pas un zip OpenXML lisible.
            $neededColumns = @(1, 2, 9, 11, 13, 14, 15, 18)
            $lastRow = 1
            foreach ($columnIndex in $neededColumns) {
                $columnLast = 1
                try {
                    $columnLast = [int]$sheet.Cells.Item($sheet.Rows.Count, [int]$columnIndex).End(-4162).Row
                }
                catch {
                    $columnLast = 1
                }
                if ($columnLast -gt $lastRow) { $lastRow = $columnLast }
            }
            if ($lastRow -gt 100000) { $lastRow = 100000 }
            $columnData = @{}
            foreach ($columnIndex in $neededColumns) {
                $columnData[[string]$columnIndex] = @(Get-LiaisonColumnText -Worksheet $sheet -Column ([int]$columnIndex) -StartRow 1 -EndRow $lastRow)
            }
            $rows = New-Object System.Collections.Generic.List[object]
            for ($index = 0; $index -lt $lastRow; $index++) {
                $dateDemande = [string]$columnData['1'][$index]
                $numero = [string]$columnData['2'][$index]
                $probleme = [string]$columnData['9'][$index]
                $demandeur = [string]$columnData['11'][$index]
                $priorite = [string]$columnData['13'][$index]
                $responsable = [string]$columnData['14'][$index]
                $dateResolution = [string]$columnData['15'][$index]
                $solution = [string]$columnData['18'][$index]
                if ([string]::IsNullOrWhiteSpace($probleme) -and [string]::IsNullOrWhiteSpace($solution)) { continue }
                [void]$rows.Add([pscustomobject]@{
                    Numero = $numero
                    Probleme = $probleme
                    Solution = $solution
                    Demandeur = $demandeur
                    DateDemande = $dateDemande
                    Responsable = $responsable
                    DateResolution = $dateResolution
                    Priorite = $priorite
                })
            }
            Write-Information ('lecture Excel : derniere ligne ' + $lastRow + ', ' + $rows.Count + ' ligne(s) avec probleme ou solution.') -InformationAction Continue
            return ($rows.ToArray() | ConvertTo-Json -Compress -Depth 3)
        }
        catch {
            $retryMessage = [string]$_.Exception.Message
            if ($null -ne $sheet) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) } catch { }
                $sheet = $null
            }
            Close-ServerWorkbook -Workbook $workbook -Created $workbookCreated
            $workbook = $null
            $workbookCreated = $false
            if (-not (Test-LiaisonRetry $retryMessage) -or $attempt -ge 5) { throw }
            Start-Sleep -Milliseconds (400 * $attempt)
        }
        }
        }
        finally {
            if ($null -ne $sheet) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($sheet) } catch { }
                $sheet = $null
            }
            Close-ServerWorkbook -Workbook $workbook -Created $workbookCreated
            $workbook = $null
            $workbookCreated = $false
            if ($null -ne $excel) {
                try { $excel.DisplayAlerts = $previousAlerts } catch { }
                if ($started) {
                    try { $excel.Quit() } catch { }
                    try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($excel) } catch { }
                }
                $excel = $null
            }
        }
    }

    $session = [System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $runspace = [runspacefactory]::CreateRunspace($session)
    $runspace.ApartmentState = 'STA'
    $runspace.Open()
    $powershell = [powershell]::Create()
    try {
        $powershell.Runspace = $runspace
        [void]$powershell.AddScript($reader).AddArgument($path)
        $handle = $powershell.BeginInvoke()
        if (-not $handle.AsyncWaitHandle.WaitOne(180000)) {
            try { $powershell.Stop() } catch { }
            try { [void]$handle.AsyncWaitHandle.WaitOne(8000) } catch { }
            try { $null = $powershell.EndInvoke($handle) } catch { }
            Write-PlaniLog -Text 'AVERTISSEMENT : délai dépassé (180 s) pendant l''ouverture du tableau de liaison.' -ColorName 'Gold'
            return (New-PlaniLiaisonResult -Open $map -Items $items)
        }
        $output = @($powershell.EndInvoke($handle))
        foreach ($warning in @($powershell.Streams.Warning)) {
            if ($null -eq $warning) { continue }
            Write-PlaniLog -Text ('Point Q & A : ' + [string]$warning.Message) -ColorName 'Gold'
        }
        foreach ($information in @($powershell.Streams.Information)) {
            if ($null -eq $information) { continue }
            Write-PlaniLog -Text ('Point Q & A : ' + [string]$information.MessageData) -ColorName 'Blue'
        }
        $json = ''
        if ($output.Count -gt 0 -and $null -ne $output[0]) {
            $json = [string]$output[0]
        }
        if ($powershell.HadErrors -and [string]::IsNullOrWhiteSpace($json)) {
            $detail = @($powershell.Streams.Error | ForEach-Object { $_.Exception.Message }) -join ' '
            if ([string]::IsNullOrWhiteSpace($detail)) { $detail = 'Lecture Excel interrompue.' }
            throw $detail
        }
        if ([string]::IsNullOrWhiteSpace($json) -or $json -eq 'null') {
            $json = '[]'
        }
        # Windows PowerShell 5.1 rend un tableau JSON comme un seul objet : on le deplie.
        $cellRows = New-Object System.Collections.Generic.List[object]
        foreach ($parsedItem in @(ConvertFrom-Json -InputObject $json)) {
            if ($parsedItem -is [System.Array]) {
                foreach ($innerItem in $parsedItem) { [void]$cellRows.Add($innerItem) }
            }
            else {
                [void]$cellRows.Add($parsedItem)
            }
        }
        foreach ($row in $cellRows) {
            if ($null -eq $row) { continue }
            [void](Add-PlaniLiaisonPoint -Order ([string]$row.Numero) -Problem ([string]$row.Probleme) -Solution ([string]$row.Solution) -Demandeur ([string]$row.Demandeur) -DateDemande ([string]$row.DateDemande) -Responsable ([string]$row.Responsable) -DateResolution ([string]$row.DateResolution) -Priorite ([string]$row.Priorite) -Map $map -Items $items)
        }
    }
    catch {
        Clear-PlaniPendingUiError
        Write-PlaniLog -Text ('AVERTISSEMENT : tableau de liaison illisible : ' + $_.Exception.Message) -ColorName 'Gold'
        return (New-PlaniLiaisonResult -Open @{} -Items @{})
    }
    finally {
        try { $powershell.Dispose() } catch { }
        try { $runspace.Close() } catch { }
        try { $runspace.Dispose() } catch { }
        Clear-PlaniPendingUiError
    }

    $itemCount = 0
    foreach ($itemKey in @($items.Keys)) {
        $itemCount += $items[$itemKey].Count
    }
    $result = New-PlaniLiaisonResult -Open $map -Items $items
    $script:PlaniLastLiaison = $result
    Write-PlaniLog -Text ('Point Q & A : ' + $itemCount + ', dont ' + $map.Count + ' ouvert(s), ' + $items.Count + ' commande(s)') -ColorName 'Green'
    return $result
}

function New-PlaniLiaisonResult {
    param($Open, $Items)

    if ($null -eq $Open) { $Open = @{} }
    if ($null -eq $Items) { $Items = @{} }
    return [pscustomobject]@{
        Open = $Open
        Items = $Items
    }
}

function Write-PlaniPointQaDetails {
    param($Items, $Open, $Lignes, $CommandeParVp)

    if ($null -eq $Items -or $Items.Count -eq 0) { return }
    try { Clear-PlaniPendingUiError } catch { }

    $present = @{}
    try {
        if ($null -ne $Lignes) {
            foreach ($ligne in $Lignes) {
                if ($null -eq $ligne -or -not $ligne.Ready) { continue }
                $tableRows = $ligne.Rows
                if ($null -eq $tableRows) { continue }
                $rowIndex = 0
                foreach ($tableRow in $tableRows) {
                    if ($rowIndex -lt 1) { $rowIndex++; continue }
                    $rowIndex++
                    $cellCount = 0
                    if ($tableRow -is [System.Array]) { $cellCount = $tableRow.Length }
                    elseif ($tableRow -is [System.Collections.IList]) { $cellCount = $tableRow.Count }
                    if ($cellCount -le 2) { continue }
                    $vp = [string]$tableRow[2]
                    if ([string]::IsNullOrWhiteSpace($vp) -or $null -eq $CommandeParVp -or -not $CommandeParVp.ContainsKey($vp)) { continue }
                    foreach ($bit in ([string]$CommandeParVp[$vp]).Split(',')) {
                        $presentKey = ConvertTo-PlaniCommandeKey $bit
                        if (-not [string]::IsNullOrWhiteSpace($presentKey)) { $present[$presentKey] = $true }
                    }
                }
            }
        }
    }
    catch {
        Write-PlaniLog -Text ('AVERTISSEMENT : place des points Q & A non calculee : ' + $_.Exception.Message) -ColorName 'Gold'
        $present = @{}
    }

    foreach ($key in @($Items.Keys | Sort-Object)) {
        $pointList = $Items[$key]
        foreach ($item in $pointList) {
            if ($null -eq $item) { continue }
            $shown = ([string]$item.Numero).Trim()
            if ([string]::IsNullOrWhiteSpace($shown)) { $shown = [string]$key }
                    $dateDemande = (([string]$item.DateDemande) -replace '\s+', ' ').Trim()
                    if ([string]::IsNullOrWhiteSpace($dateDemande)) { $dateDemande = '—' }
                    $responsable = (([string]$item.Responsable) -replace '\s+', ' ').Trim()
                    if ([string]::IsNullOrWhiteSpace($responsable)) { $responsable = '—' }
                    $dateResolution = (([string]$item.DateResolution) -replace '\s+', ' ').Trim()
                    if ([string]::IsNullOrWhiteSpace($dateResolution)) { $dateResolution = '—' }
                    $demandeur = (([string]$item.Demandeur) -replace '\s+', ' ').Trim()
                    if ([string]::IsNullOrWhiteSpace($demandeur)) { $demandeur = '—' }
                    $problem = (([string]$item.Probleme) -replace '\s+', ' ').Trim()
            $solution = (([string]$item.Solution) -replace '\s+', ' ').Trim()
            if ($problem.Length -gt 90) { $problem = $problem.Substring(0, 90).Trim() + '...' }
            if ($solution.Length -gt 90) { $solution = $solution.Substring(0, 90).Trim() + '...' }
            if ([string]::IsNullOrWhiteSpace($problem)) { $problem = '(probleme vide)' }
            if ([string]::IsNullOrWhiteSpace($solution)) { $solution = 'sans solution' }
            $place = 'absent du tableau du jour'
            $color = 'Gold'
            if ($present.ContainsKey([string]$key)) {
                $place = 'dans le tableau, sous les PowerPoint'
                $color = 'Black'
            }
            $flag = ''
            if (-not [string]::IsNullOrWhiteSpace([string]$item.Probleme) -and [string]::IsNullOrWhiteSpace([string]$item.Solution) -and [string]::IsNullOrWhiteSpace([string]$item.DateResolution)) {
                $niveauFlag = ConvertTo-PlaniOpenLevel $item.Priorite
                $couleurFlag = 'rouge'
                if ($niveauFlag -eq 2) { $couleurFlag = 'orange' } elseif ($niveauFlag -ge 3) { $couleurFlag = 'jaune' }
                $flag = ' | ouvert, ligne ' + $couleurFlag
            }
                    Write-PlaniLog -Text ('  ' + $shown + ' | ' + $dateDemande + ' | ' + $demandeur + ' | ' + $problem + ' | ' + $responsable + ' | ' + $dateResolution + ' | ' + $solution + $flag + ' | ' + $place) -ColorName $color
        }
    }
}

function Write-PlaniDuree {
    param([System.Diagnostics.Stopwatch]$Stopwatch)

    if ($null -eq $Stopwatch) { return }
    $Stopwatch.Stop()
    $elapsed = $Stopwatch.Elapsed
    if ($elapsed.TotalMinutes -ge 1) {
        $text = '{0} min {1:00} s' -f [int][Math]::Floor($elapsed.TotalMinutes), $elapsed.Seconds
    }
    else {
        $text = ([Math]::Round($elapsed.TotalSeconds, 1)).ToString('0.0', [cultureinfo]::GetCultureInfo('fr-FR')) + ' s'
    }
    Write-PlaniLog -Text ('Duree du traitement : ' + $text) -ColorName 'Blue'
}

function Invoke-PlaniMaj {
    if ($script:PlaniRunning) {
        return
    }
    $script:PlaniRunning = $true
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    try {
        $day = [datetime]::Today
        $culture = [cultureinfo]::GetCultureInfo('fr-FR')
        $dayTitle = $day.ToString('dddd d MMMM yyyy', $culture)
        if ($dayTitle.Length -gt 0) {
            $dayTitle = $dayTitle.Substring(0, 1).ToUpper() + $dayTitle.Substring(1)
        }
        Write-PlaniLog -Text ('Jour : ' + $dayTitle) -ColorName 'Blue'

        $config = Import-PlaniConfig -LiteralPath $configPath
        Write-PlaniLog -Text ('Configuration : ' + $configPath)
        $outputFile = Resolve-PlaniOutputFile -Config $config -NonoRoot $nonoRoot
        $outputDir = Split-Path -Parent $outputFile
        if (-not (Test-Path -LiteralPath $outputDir -PathType Container)) {
            New-Item -ItemType Directory -Path $outputDir -Force | Out-Null
        }
        Write-PlaniLog -Text ('Sortie : ' + $outputFile)

        Write-PlaniLog -Text 'Chargement de la base commandes...'
        $commandeParVp = Get-PlaniCommandeIndex -DataDir $dataDir
        Write-PlaniLog -Text ('Index commandes : ' + $commandeParVp.Count + ' VP') -ColorName 'Green'
        $suiveurParCommande = Get-PlaniSuiveurIndex -DataDir $dataDir
        $suiveurCount = 0
        $raCount = 0
        $assistantCount = 0
        $rmElecCount = 0
        $rmvCount = 0
        foreach ($pilotageKey in @($suiveurParCommande.Keys)) {
            $pilotageHit = $suiveurParCommande[$pilotageKey]
            if (-not [string]::IsNullOrWhiteSpace([string]$pilotageHit.Suiveur)) { $suiveurCount++ }
            if (-not [string]::IsNullOrWhiteSpace([string]$pilotageHit.RaBe)) { $raCount++ }
            if (-not [string]::IsNullOrWhiteSpace([string]$pilotageHit.Assistant)) { $assistantCount++ }
            if (-not [string]::IsNullOrWhiteSpace([string]$pilotageHit.RmElec)) { $rmElecCount++ }
            if (-not [string]::IsNullOrWhiteSpace([string]$pilotageHit.Rmv)) { $rmvCount++ }
        }
        Write-PlaniLog -Text ('Suiveurs de marché : ' + $suiveurCount) -ColorName 'Green'
        Write-PlaniLog -Text ('RA BE : ' + $raCount) -ColorName 'Green'
        Write-PlaniLog -Text ('Assistant BE : ' + $assistantCount) -ColorName 'Green'
        Write-PlaniLog -Text ('RM Elec : ' + $rmElecCount) -ColorName 'Green'
        Write-PlaniLog -Text ('RMV : ' + $rmvCount) -ColorName 'Green'
        $modeles = @(Get-PlaniModeles -DataDir $dataDir)
        Write-PlaniLog -Text ('Modeles : ' + @($modeles).Count)
        $pathPosteMap = Get-PlaniPathPosteMap -DataDir $dataDir
        Write-PlaniLog -Text ('Chemins de postes : ' + ((@($pathPosteMap.Keys) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }) -join ', '))
        Write-PlaniLog -Text 'Chargement des emplacements methode...'
        $vanMethode = Get-PlaniVanMethode -DataDir $dataDir
        Write-PlaniLog -Text ('Emplacements methode : ' + $vanMethode.Count + ' VAN') -ColorName 'Green'
        $nomsPa = Get-PlaniNomsPa -DataDir $dataDir
        Write-PlaniLog -Text ('Auteurs PA : ' + $nomsPa.Count)

        $tractionDir = Resolve-PlaniTractionDir -Config $config -NonoRoot $nonoRoot
        Write-PlaniLog -Text ('Dossier traction : ' + $tractionDir)
        $tractionSources = @(Get-PlaniTractionSources -Directory $tractionDir)
        $rowsBySuffix = @{}
        foreach ($source in $tractionSources) {
            Write-PlaniLog -Text ('Lecture ' + [System.IO.Path]::GetFileName($source.Path))
            $rows = @(Get-PlaniPositionViRows -WorkbookPath $source.Path)
            $tractionCsv = Join-Path $dataDir $source.CsvName
            Export-PlaniTractionCsv -CsvPath $tractionCsv -Rows $rows
            $kept = [Math]::Max(0, @($rows).Count - 1)
            Write-PlaniLog -Text ('  ' + $source.CsvName + ' : ' + $kept + ' ligne(s), date precedente, jour et 2 dates suivantes') -ColorName 'Green'
            $rowsBySuffix[$source.Suffix] = $rows
        }
        $lignes = New-Object System.Collections.Generic.List[object]
        $cachePptx = New-PlaniCachePptx
        foreach ($suffix in @('EG0', 'EL0', 'NG0')) {
            $ready = $rowsBySuffix.ContainsKey($suffix)
            $lineRows = $null
            $auteurs = $null
            if ($ready) {
                $lineRows = $rowsBySuffix[$suffix]
                $lineMap = $null
                if ($null -ne $pathPosteMap -and $pathPosteMap.ContainsKey($suffix)) {
                    $lineMap = $pathPosteMap[$suffix]
                }
                else {
                    Write-PlaniLog -Text ($suffix + ' : ligne absente de postes.json') -ColorName 'Gold'
                }
                Write-PlaniLog -Text ('Ramasse ' + $suffix) -ColorName 'Blue'
                $auteurs = Get-PlaniProprietairesCellules -Rows $lineRows -Day $day -VanMethode $vanMethode -PostePaths $lineMap -Noms $nomsPa -CachePartage $cachePptx
                $authorCount = 0
                if ($null -ne $auteurs) {
                    $authorCount = @($auteurs.Keys).Count
                }
                Write-PlaniLog -Text ('  ' + $authorCount + ' cellule(s) avec auteurs') -ColorName 'Green'
            }
            else {
                Write-PlaniLog -Text ($suffix + ' : classeur absent, onglet en cours de construction') -ColorName 'Gold'
            }
            [void]$lignes.Add([pscustomobject]@{
                Suffix = $suffix
                Ready = [bool]$ready
                Rows = $lineRows
                Auteurs = $auteurs
            })
        }
        $legacyCsv = Join-Path $dataDir 'Traction.csv'
        if (Test-Path -LiteralPath $legacyCsv) {
            Remove-Item -LiteralPath $legacyCsv -Force
            Write-PlaniLog -Text 'Ancien Traction.csv retire'
        }
        Write-PlaniLog -Text 'Lecture des points Q & A...'
        $script:PlaniLastLiaison = $null
        $liaison = New-PlaniLiaisonResult -Open @{} -Items @{}
        try {
            $liaison = Get-PlaniOpenCommandes -Config $config
        }
        catch {
            Clear-PlaniPendingUiError
            Write-PlaniLog -Text ('AVERTISSEMENT : tableau de liaison illisible : ' + $_.Exception.Message) -ColorName 'Gold'
        }
        if ($null -eq $liaison -and $null -ne $script:PlaniLastLiaison) {
            $liaison = $script:PlaniLastLiaison
        }
        if ($null -eq $liaison) { $liaison = New-PlaniLiaisonResult -Open @{} -Items @{} }
        $openCommandes = $liaison.Open
        try {
            $planiErrorAction = $ErrorActionPreference
            $ErrorActionPreference = 'Continue'
            Write-PlaniPointQaDetails -Items $liaison.Items -Open $openCommandes -Lignes $lignes -CommandeParVp $commandeParVp
        }
        catch {
            Clear-PlaniPendingUiError
            Write-PlaniLog -Text ('AVERTISSEMENT : detail des points Q & A non ecrit : ' + $_.Exception.Message) -ColorName 'Gold'
        }
        finally {
            $ErrorActionPreference = $planiErrorAction
        }
        $resumes = Get-PlaniResumeIndex -DataDir $dataDir
        $marcheParVan = Get-PlaniMarcheParVan -Lignes $lignes
        $pilotRows = Get-PlaniPilotRows -SuiveurParCommande $suiveurParCommande -MarcheParVan $marcheParVan -OpenCommandes $openCommandes -Day $day -Resumes $resumes
        $pilotCount = 0
        if ($null -ne $pilotRows) { $pilotCount = $pilotRows.Count }
        Write-PlaniLog -Text ('Pilot : ' + $pilotCount + ' commande(s) (entrée EL après J - 60, ou semaine de passage)') -ColorName 'Green'
        $sopPeriode = Get-PlaniSopPeriode -Config $config
        $vue3d = Get-PlaniVue3D -Config $config
        if ($vue3d) { Write-PlaniLog -Text 'Vue 3D du bus : activee (case 3D).' -ColorName 'Green' }
        $sopCommandes = @(Get-PlaniSopCommandes -PilotRows $pilotRows -Lignes $lignes -CommandeParVp $commandeParVp -VanMethode $vanMethode -Day $day -Depuis $sopPeriode.Depuis -Jusqua $sopPeriode.Jusqua)
        $sopPilot = @($sopCommandes | Where-Object { $_.Origine -eq 'Pilot' }).Count
        Write-PlaniLog -Text ('SOP : Entrée EL de J - ' + $sopPeriode.Depuis + ' à J + ' + $sopPeriode.Jusqua + ' : ' + $sopPilot + ' commande(s) de Pilot sur ' + $pilotCount + ', plus ' + ($sopCommandes.Count - $sopPilot) + ' du planning des lignes') -ColorName 'Green'
        $postesParLigne = Get-PlaniPostesParLigne -DataDir $dataDir -Lignes @('EG0', 'EL0', 'NG0')
        $sopParCommande = Get-PlaniSopParCommande -Commandes $sopCommandes -PathPosteMap $pathPosteMap -PostesParLigne $postesParLigne -Noms $nomsPa -CachePartage $cachePptx
        $resumeCount = 0
        if ($null -ne $resumes) { $resumeCount = $resumes.Count }
        Write-PlaniLog -Text ('Résumés Suivi commandes : ' + $resumeCount) -ColorName 'Green'
        $logoDataUri = Get-PlaniLogoDataUri -Directory $scriptDir
        if ([string]::IsNullOrWhiteSpace($logoDataUri)) {
            Write-PlaniLog -Text ('Logo absent : déposez logo.png dans ' + $scriptDir) -ColorName 'Gold'
        }
        else {
            Write-PlaniLog -Text 'Logo intégré à la page.' -ColorName 'Green'
        }
        $echangeLogoUri = Get-PlaniPngDataUri -Path (Join-Path $scriptDir 'logo_echange.png')
        if ([string]::IsNullOrWhiteSpace($echangeLogoUri)) {
            Write-PlaniLog -Text ('Logo liaison absent : déposez logo_echange.png dans ' + $scriptDir) -ColorName 'Gold'
        }
        else {
            Write-PlaniLog -Text 'Logo liaison intégré à la page.' -ColorName 'Green'
        }
        Write-PlaniLog -Text 'Ecriture du HTML...'
        $html = New-PlaniProdHtml -CommandeParVp $commandeParVp -SuiveurParCommande $suiveurParCommande -Modeles $modeles -Lignes $lignes -Day $day -OpenCommandes $openCommandes -LiaisonItems $liaison.Items -PilotRows $pilotRows -Resumes $resumes -LogoDataUri $logoDataUri -EchangeLogoDataUri $echangeLogoUri -PlansDir (Resolve-PlaniPlansDir -Config $config -NonoRoot $nonoRoot) -SopParCommande $sopParCommande -SopPeriode $sopPeriode -Vue3D $vue3d
        $utf8 = New-Object System.Text.UTF8Encoding $true
        [System.IO.File]::WriteAllText($outputFile, $html, $utf8)
        Write-PlaniLog -Text ('Plani_prod.html ecrit : ' + $outputFile) -ColorName 'Green'
        $demandeDir = Resolve-PlaniDemandePlansDir -Config $config -NonoRoot $nonoRoot
        if ([string]::IsNullOrWhiteSpace($demandeDir)) {
            Write-PlaniLog -Text 'Demande de plans : DemandePlansDir non indique, fichier non ecrit.' -ColorName 'Gold'
        }
        else {
            try {
                $allPlans = Get-PlaniPlanNumbers -Index $resumes -Commandes $script:PlaniCommandesAffichees
                $demandeFile = Write-PlaniDemandePlans -Dir $demandeDir -Plans $allPlans -Now (Get-Date)
                if ([string]::IsNullOrWhiteSpace($demandeFile)) {
                    Write-PlaniLog -Text 'Demande de plans : aucun plan pour les commandes affichees, fichier non ecrit.' -ColorName 'Gold'
                }
                else {
                    Write-PlaniLog -Text ('Demande de plans ecrite (' + $allPlans.Count + ' plan(s) pour ' + $script:PlaniCommandesAffichees.Count + ' commande(s) affichee(s)) : ' + $demandeFile) -ColorName 'Green'
                }
            }
            catch {
                Write-PlaniLog -Text ('Demande de plans non ecrite : ' + $_.Exception.Message) -ColorName 'Gold'
            }
        }
        Write-PlaniLog -Text 'Termine.' -ColorName 'Green'
        Write-PlaniDuree -Stopwatch $stopwatch
    }
    catch {
        $detail = $_.Exception.Message
        if ($_.InvocationInfo -and $_.InvocationInfo.ScriptLineNumber -gt 0) {
            $detail = $detail + ' (ligne ' + $_.InvocationInfo.ScriptLineNumber + ')'
        }
        Write-PlaniLog -Text $detail -ColorName 'Red'
        Write-PlaniDuree -Stopwatch $stopwatch
    }
    finally {
        $script:PlaniRunning = $false
    }
}

if (-not $NoRun) {
    Invoke-PlaniMaj
}
