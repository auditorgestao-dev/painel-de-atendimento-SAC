// Processamento das exportações (ESL, portal Boticário, ConnectOmni) -> JSON agregado para o painel.
// Mesmas regras do modelo Power BI EntregaJa_Gestao. Compatível com C# 5 (Add-Type do Windows PowerShell 5.1).
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Microsoft.VisualBasic.FileIO;

public class EtlPainel
{
    static readonly CultureInfo BR = CultureInfo.GetCultureInfo("pt-BR");
    static readonly CultureInfo INV = CultureInfo.InvariantCulture;
    static readonly Regex RxPlaca = new Regex("^[A-Z]{3}[0-9][A-Z0-9][0-9]{2}$");
    const char S = '\u001f';
    public const string BOT_MULTI = "BOTICÁRIO MULTIMARCAS", BOT_MONO = "BOTICÁRIO MONOMARCA";

    public Dictionary<string, double> Par = new Dictionary<string, double>();
    public List<string> Log = new List<string>();
    public string FontesJson = "[]";   // [{nome, origem, atualizadoEm}] montado pelo script
    DateTime agora, hoje;

    class Bot { public string Cli, St, Cat, Uo, Motivo, Causa, Tags, Base; public DateTime? Dts, Prazo; public double Vnf, Vfr; public int Qtd; public bool Acar; }
    class Esl { public string Cli, Uf, Cid, Bai, Nf, Doc, Placa, Key, Base; public double Vnf; public DateTime? Df, Dp, De; public bool Princ; }
    // Base operacional pela UF de destino: SP = São Paulo, RJ = Rio de Janeiro, demais = Outras
    static string BaseUf(string uf) { var u = (uf ?? "").Trim().ToUpperInvariant(); return u == "SP" ? "SP" : u == "RJ" ? "RJ" : "Outras"; }
    static string Dia(DateTime? d) { return d.HasValue ? d.Value.ToString("yyyy-MM-dd") : null; }
    static string FaixaParado(double dias) { return dias <= 3 ? "1 a 3 dias" : dias <= 7 ? "4 a 7 dias" : dias <= 15 ? "8 a 15 dias" : "Mais de 15 dias"; }

    // ---------- utilidades ----------
    static TextFieldParser Reader(string path, string delim, Encoding enc)
    { var p = new TextFieldParser(path, enc); p.SetDelimiters(delim); p.HasFieldsEnclosedInQuotes = true; return p; }
    static Dictionary<string, int> Idx(string[] h)
    { var d = new Dictionary<string, int>(); for (int i = 0; i < h.Length; i++) d[h[i].Trim()] = i; return d; }
    static string G(string[] r, Dictionary<string, int> ix, string c) { int i; return ix.TryGetValue(c, out i) && i < r.Length ? r[i] : null; }
    static string Dig(string s) { if (string.IsNullOrEmpty(s)) return ""; var b = new StringBuilder(); foreach (var ch in s) if (ch >= '0' && ch <= '9') b.Append(ch); return b.ToString(); }
    static DateTime? Dt(string s, CultureInfo c) { DateTime d; if (!string.IsNullOrWhiteSpace(s) && DateTime.TryParse(s, c, DateTimeStyles.None, out d)) return d; return null; }
    static double Num(string s, CultureInfo c) { double v; if (!string.IsNullOrWhiteSpace(s) && double.TryParse(s, NumberStyles.Any, c, out v)) return v; return 0; }
    static string Mes(DateTime? d) { return d.HasValue ? d.Value.ToString("yyyy-MM") : null; }
    public static string Norm(string t)
    {
        if (string.IsNullOrEmpty(t)) return "";
        var n = t.Trim().ToUpperInvariant().Normalize(NormalizationForm.FormD); var b = new StringBuilder();
        foreach (var ch in n) if (CharUnicodeInfo.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark) b.Append(ch);
        return b.ToString();
    }
    static string Placa(string t)
    {
        var u = Regex.Replace(Norm(t), "[^A-Z0-9]", "");
        if (u.Length == 9 && u.StartsWith("DD")) u = u.Substring(2); else if (u.Length == 8 && u.StartsWith("D")) u = u.Substring(1);
        return RxPlaca.IsMatch(u) ? u : null;
    }
    static string PlacaTexto(string t)
    {
        if (string.IsNullOrEmpty(t)) return null;
        foreach (var k in Norm(t).Replace("-", "").Split(new[] { ' ', '.', ',', ';', ':', '/', '(', ')', '_', '|', '*', '#' }))
            if (RxPlaca.IsMatch(k)) return k;
        return null;
    }
    // O Boticário fica só em Monomarca (CD Campina Grande do Sul / CGS) e Multimarcas (CD Cajamar / CAJ).
    // Outros pagadores "BOTICARIO ..." são classificados pela cidade de origem do frete.
    static string Cliente(string p, string origem)
    {
        var s = (p ?? "").Trim();
        if (s == "BOTICARIO - CAJ") return BOT_MULTI; if (s == "BOTICARIO - CGS") return BOT_MONO;
        if (s.StartsWith("KALUNGA")) return "KALUNGA"; if (s.StartsWith("GIMBA")) return "GIMBA";
        if (s.StartsWith("BOTICARIO") || s.StartsWith("GB BELEZA")) return Norm(origem).Contains("CAMPINA GRANDE") ? BOT_MONO : BOT_MULTI;
        if (s == "") return "NAO INFORMADO"; return s;
    }
    static readonly HashSet<string> EmAndamento = new HashSet<string> { "Processamento na filial", "Saiu para entrega", "Despachado", "Coletado", "Aguardando coleta" };
    static string Categoria(string s)
    {
        s = s ?? "";
        if (s == "Entregue") return "Entregue"; if (s == "Devolvido") return "Devolvido"; if (s.StartsWith("Extravio")) return "Extravio";
        if (s == "Roubo") return "Sinistro"; if (s == "Cancelado") return "Cancelado"; if (s == "Avaria") return "Avaria";
        return EmAndamento.Contains(s) ? "Em andamento" : "Retorno em aberto";
    }
    static string Causa(string st, string det)
    {
        var t = Norm(det).ToLowerInvariant();
        if (st == "Extravio apos acareacao") return "Acareação sem retorno / contestada";
        if (t.Contains("ausencia de movimentacao")) return "Sem movimentação / atraso +15 dias";
        if (t.Contains("sem movimentacao")) return "Coletado/Despachado sem movimentação";
        if (t.Contains("carta controle")) return "Carta controle"; if (t.Contains("extravio total")) return "Extravio total";
        if (t.Contains("caixa trocada")) return "Caixa trocada"; if (t.Contains("devolucao + 30")) return "Em devolução +30 dias";
        if (t.Contains("seguir com o extravio")) return "Extravio autorizado via atendimento"; return "Outros";
    }
    static void Add(Dictionary<string, double[]> h, string key, params double[] v)
    { double[] a; if (!h.TryGetValue(key, out a)) { a = new double[v.Length]; h[key] = a; } for (int i = 0; i < v.Length; i++) a[i] += v[i]; }
    static string J(string s)
    {
        if (s == null) return "null"; var b = new StringBuilder("\"");
        foreach (var ch in s) { if (ch == '"') b.Append("\\\""); else if (ch == '\\') b.Append("\\\\"); else if (ch < ' ') b.Append(' '); else b.Append(ch); }
        return b.Append('"').ToString();
    }
    static string Nj(double v) { return Math.Round(v, 2).ToString(INV); }
    static string Rows(Dictionary<string, double[]> h)
    {
        var b = new StringBuilder("["); bool first = true;
        foreach (var kv in h)
        {
            if (!first) b.Append(','); first = false; b.Append('[');
            b.Append(string.Join(",", kv.Key.Split(S).Select(J))); foreach (var v in kv.Value) b.Append(',').Append(Nj(v)); b.Append(']');
        }
        return b.Append(']').ToString();
    }
    double P(string n, double d) { double v; return Par.TryGetValue(n, out v) ? v : d; }

    // ---------- processamento ----------
    // Todas as tabelas saem por DIA (yyyy-MM-dd) + cliente + base (SP / RJ / Outras), para o painel filtrar dia a dia ou por mês.
    public string Run(string arqESL, string arqBotMulti, string arqBotMono, string arqAtendCsv)
    {
        agora = DateTime.Now; hoje = agora.Date;
        double limParado = P("LimiteDiasParado", 1), limTrat = P("LimiteTratativaMin", 15);

        // 1. Boticário (portal): Multimarcas e Monomarca
        var bots = new List<Bot>(); var botKey = new Dictionary<string, Bot>();
        foreach (var src in new[] { new[] { arqBotMulti, BOT_MULTI }, new[] { arqBotMono, BOT_MONO } })
        {
            using (var p = Reader(src[0], ",", Encoding.UTF8))
            {
                var ix = Idx(p.ReadFields());
                while (!p.EndOfData)
                {
                    var r = p.ReadFields(); var st = G(r, ix, "Status") ?? ""; var det = G(r, ix, "Status (detalhe)"); var tags = G(r, ix, "Tags") ?? "";
                    var o = new Bot { Cli = src[1], St = st, Cat = Categoria(st), Dts = Dt(G(r, ix, "Status (hora efetuada)"), INV), Prazo = Dt(G(r, ix, "Prazo Cliente"), INV),
                        Vnf = Num(G(r, ix, "Valor Nota Fiscal"), INV), Vfr = Num(G(r, ix, "Valor do frete"), INV), Qtd = (int)Num(G(r, ix, "Quantidade de Ocorrências"), INV),
                        Uo = G(r, ix, "Última Ocorrência (Status)"), Tags = tags, Base = BaseUf(G(r, ix, "UF")) };
                    o.Motivo = string.IsNullOrEmpty(o.Uo) ? st : o.Uo;
                    o.Causa = o.Cat == "Extravio" ? Causa(st, det) : "";
                    var t = Norm(tags + " " + st + " " + det).ToLowerInvariant(); o.Acar = t.Contains("acareacao") || t.Contains("alegacao");
                    bots.Add(o);
                    long nf; if (long.TryParse(Dig(G(r, ix, "Nota 1 Número")), out nf))
                    {
                        var k = o.Cli + "|" + nf; Bot prev;
                        if (!botKey.TryGetValue(k, out prev) || (o.Dts.HasValue && (!prev.Dts.HasValue || o.Dts > prev.Dts))) botKey[k] = o;
                    }
                }
            }
        }
        Log.Add("Boticario: " + bots.Count);

        // 2. ESL
        var esl = new List<Esl>();
        using (var p = Reader(arqESL, ";", Encoding.GetEncoding(1252)))
        {
            var ix = Idx(p.ReadFields());
            while (!p.EndOfData)
            {
                var r = p.ReadFields(); if (r.Length < 22) continue;
                var uf = G(r, ix, "UF Destino");
                esl.Add(new Esl { Cli = Cliente(G(r, ix, "Pagador"), G(r, ix, "Origem")), Uf = uf, Base = BaseUf(uf), Cid = Norm(G(r, ix, "Destino")), Bai = Norm(G(r, ix, "Bairro")),
                    Nf = Dig(G(r, ix, "NF")), Doc = G(r, ix, "Documento"), Vnf = Num(G(r, ix, "Valor NF"), BR), Placa = Placa((r[17] ?? "").Replace("=", "").Replace("\"", "")),
                    Df = Dt(G(r, ix, "Data frete"), BR), Dp = Dt(G(r, ix, "Previsao"), BR), De = Dt(G(r, ix, "Entrega"), BR) });
            }
        }
        Log.Add("ESL: " + esl.Count);
        var vistos = new HashSet<string>();
        foreach (var e in esl.OrderBy(x => x.Df ?? DateTime.MaxValue))
        {
            long nf; e.Key = long.TryParse(e.Nf, out nf) ? e.Cli + "|" + nf : null;
            e.Princ = e.Key == null || vistos.Add(e.Key);
        }

        var slaD = new Dictionary<string, double[]>(); var cidD = new Dictionary<string, double[]>(); var plaD = new Dictionary<string, double[]>();
        var plaBai = new Dictionary<string, double[]>(); var abertos = new Dictionary<string, double[]>(); var finE = new Dictionary<string, double[]>();
        var lista = new List<object[]>();
        var finais = new HashSet<string> { "Devolvido", "Extravio", "Sinistro", "Cancelado", "Avaria" };
        foreach (var e in esl)
        {
            if (!e.Princ) continue;
            Bot b = null; if (e.Key != null) botKey.TryGetValue(e.Key, out b);
            bool ent = e.De.HasValue; string dia = Dia(e.Dp), cb = e.Cli + S + e.Base;
            bool noPrazo = ent && e.Dp.HasValue && e.De <= e.Dp, atras = ent && e.Dp.HasValue && e.De > e.Dp;
            double hAtr = atras ? (e.De.Value - e.Dp.Value).TotalHours : 0;
            if (dia != null) Add(finE, dia + S + cb, 1, e.Vnf);
            if (ent && dia != null)
            {
                Add(slaD, dia + S + cb, 1, noPrazo ? 1 : 0, atras ? 1 : 0, hAtr, atras ? e.Vnf : 0);
                Add(cidD, dia + S + cb + S + (e.Uf ?? "") + " · " + e.Cid, 1, atras ? 1 : 0);
                if (e.Placa != null && !e.Placa.StartsWith("RIO20") && !e.Placa.StartsWith("SEG10"))
                {
                    Add(plaD, dia + S + cb + S + e.Placa, 1, noPrazo ? 1 : 0, atras ? 1 : 0);
                    var bai = string.IsNullOrEmpty(e.Bai) ? "SEM BAIRRO" : e.Bai;
                    Add(plaBai, Mes(e.Dp) + S + cb + S + e.Placa + S + bai, 1, noPrazo ? 1 : 0);
                }
            }
            if (!ent)
            {
                if (b != null && finais.Contains(b.Cat)) continue;
                int diasVenc = e.Dp.HasValue && e.Dp.Value.Date < hoje ? (hoje - e.Dp.Value.Date).Days : 0;
                string farol = b != null && b.Prazo.HasValue && hoje > b.Prazo.Value.Date ? "4|Acima do prazo do cliente final"
                    : !e.Dp.HasValue ? "5|Sem previsão" : diasVenc >= 2 ? "3|Atraso de 2 dias ou mais" : diasVenc == 1 ? "2|Atraso de 1 dia" : "1|No prazo";
                DateTime? ult = b != null && b.Dts.HasValue ? b.Dts : e.Df;
                double dPar = ult.HasValue ? Math.Max(0, (agora - ult.Value).TotalDays) : 0;
                bool parado = ult.HasValue && dPar > limParado;
                string motivo = b != null && !string.IsNullOrEmpty(b.Uo) ? b.Uo : "Sem ocorrência registrada";
                string sitOp = b != null ? b.St : "Sem baixa no ESL";
                Add(abertos, (dia ?? "sem previsao") + S + cb + S + farol + S + (parado ? "1" : "0") + S + (parado ? FaixaParado(Math.Floor(dPar)) : "") + S + motivo + S + sitOp,
                    1, diasVenc, e.Vnf, parado ? Math.Floor(dPar) : 0);
                if (diasVenc >= 1 || parado)
                    lista.Add(new object[] { e.Cli, e.Base, e.Doc ?? "", e.Nf ?? "", e.Cid ?? "", e.Uf ?? "", e.Placa ?? "", dia ?? "", diasVenc, parado ? (int)Math.Floor(dPar) : 0, sitOp, motivo, e.Vnf });
            }
        }
        Log.Add("ESL agregado");

        // 3. Boticário agregado (dia do último status)
        var botD = new Dictionary<string, double[]>();
        foreach (var o in bots)
        {
            var dia = Dia(o.Dts); if (dia == null) continue;
            int reent = o.St == "Entregue" && o.Qtd >= 1 ? 1 : 0, ret = o.Qtd >= 1 || o.Cat == "Retorno em aberto" || o.Cat == "Devolvido" ? 1 : 0;
            string ac = !o.Acar ? "" : o.Cat == "Extravio" ? "Virou extravio" : Norm(o.Tags).ToLowerInvariant().Contains("sucesso") ? "Sucesso" : "Em aberto";
            string mot = o.Cat == "Retorno em aberto" || o.Cat == "Devolvido" ? o.Motivo : "";
            Add(botD, dia + S + o.Cli + S + o.Base + S + o.Cat + S + mot + S + o.Causa + S + ac, 1, o.Vnf, o.Vfr, reent, ret, reent == 1 ? o.Vfr : 0);
        }

        // 4. Atendimento (torre de controle)
        var atD = new Dictionary<string, double[]>(); var atH = new Dictionary<string, double[]>(); var atPlaca = new Dictionary<string, double[]>();
        if (arqAtendCsv != null && File.Exists(arqAtendCsv))
        {
            using (var p = Reader(arqAtendCsv, "\t", Encoding.Unicode))
            {
                var ix = Idx(p.ReadFields());
                while (!p.EndOfData)
                {
                    var r = p.ReadFields(); var di = Dt(G(r, ix, "Data início"), BR); if (!di.HasValue) continue;
                    var dep = G(r, ix, "Departamento") ?? ""; var praca = dep == "Atendimento RJ" ? "RJ" : dep == "Call Center São Paulo" ? "SP" : dep;
                    var st = G(r, ix, "Status"); bool trat = st == "Concluído", fora = st == "Fora do Horário", semH = G(r, ix, "Humano") == "Não";
                    TimeSpan ts; double? dur = TimeSpan.TryParse(G(r, ix, "Duração Total") ?? "", out ts) ? ts.TotalMinutes : (double?)null;
                    bool acima = trat && dur.HasValue && dur > limTrat; string d = Dia(di);
                    Add(atD, d + S + praca, 1, trat ? 1 : 0, fora ? 1 : 0, semH ? 1 : 0, acima ? 1 : 0, trat && dur.HasValue ? dur.Value : 0, trat && dur.HasValue ? 1 : 0);
                    Add(atH, d + S + praca + S + di.Value.Hour, 1);
                    var pl = PlacaTexto(G(r, ix, "Cliente")); if (pl != null) Add(atPlaca, d + S + praca + S + pl, 1);
                }
            }
        }
        Log.Add("Atendimento agregado");

        // 5. JSON
        Func<IEnumerable<object[]>, string> L = rs => "[" + string.Join(",", rs.Select(v => "[" + string.Join(",", v.Select(x =>
            x is int ? ((int)x).ToString(INV) : x is double ? Nj((double)x) : J((string)x))) + "]")) + "]";
        var venc = lista.Where(v => (int)v[8] >= 1).OrderByDescending(v => (int)v[8]).Take(400);
        var parados = lista.Where(v => (int)v[9] >= 1).OrderByDescending(v => (int)v[9]).ThenByDescending(v => (double)v[12]).Take(400);
        double cu; string cuJ = Par.TryGetValue("CustoUnitReentrega", out cu) ? Nj(cu) : "null";
        var sb = new StringBuilder("{");
        sb.Append("\"versao\":2,\"geradoEm\":" + J(agora.ToString("yyyy-MM-ddTHH:mm:ss")) + ",\"dataRef\":" + J(hoje.ToString("yyyy-MM-dd")) + ",\"fontes\":" + FontesJson);
        sb.Append(",\"parametros\":{\"metaSLA\":" + Nj(P("MetaSLA", 0.95)) + ",\"faixaAlertaSLA\":" + Nj(P("FaixaAlertaSLA", 0.03)) + ",\"minEntregasPlaca\":" + Nj(P("MinEntregasPlaca", 30))
            + ",\"minEntregasBairro\":" + Nj(P("MinEntregasCEP", 20)) + ",\"limiteDiasParado\":" + Nj(limParado) + ",\"limiteTratativaMin\":" + Nj(limTrat)
            + ",\"limiteTaxaRetorno\":" + Nj(P("LimiteTaxaRetorno", 0.05)) + ",\"custoUnitReentrega\":" + cuJ + "}");
        sb.Append(",\"slaD\":" + Rows(slaD) + ",\"cidD\":" + Rows(cidD) + ",\"plaD\":" + Rows(plaD) + ",\"plaBai\":" + Rows(plaBai));
        sb.Append(",\"abertos\":" + Rows(abertos) + ",\"vencidos\":" + L(venc) + ",\"parados\":" + L(parados) + ",\"finE\":" + Rows(finE) + ",\"botD\":" + Rows(botD));
        sb.Append(",\"atD\":" + Rows(atD) + ",\"atH\":" + Rows(atH) + ",\"atPlaca\":" + Rows(atPlaca) + "}");
        return sb.ToString();
    }
}
