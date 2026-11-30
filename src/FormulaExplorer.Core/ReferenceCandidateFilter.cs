using System;

namespace FormulaExplorer.Core
{
    // Conservative rejection only: true means use the full parser/resolver.
    // On another sheet, ordinary local A1 references and known scalar functions
    // cannot reach the target sheet. Names, tables, 3D, computed/UDF references,
    // external books and unfamiliar syntax always go through the full analysis.
    public static class ReferenceCandidateFilter
    {
        public static bool MayReference(FormulaCell source, RangeRef target)
        {
            if (target.SameSheet(source.Cell.Book, source.Cell.Sheet)) return true;
            var text=source.Formula;
            for(var i=0;i<text.Length;)
            {
                var ch=text[i];
                if(ch=='"')
                {
                    i++; var closed=false;
                    while(i<text.Length) { if(text[i++]!='"')continue; if(i<text.Length && text[i]=='"'){i++;continue;} closed=true;break; }
                    if(!closed)return true; continue;
                }
                if(ch=='\'')
                {
                    var start=++i; var closed=false;
                    while(i<text.Length) { if(text[i++]!='\'')continue; if(i<text.Length && text[i]=='\''){i++;continue;}closed=true;break; }
                    if(!closed)return true;
                    var qualifier=text.Substring(start,i-start-1).Replace("''", "'");
                    while(i<text.Length && char.IsWhiteSpace(text[i]))i++;
                    if(i>=text.Length || text[i++]!='!' || qualifier.IndexOfAny(new[]{':','[',']'})>=0 || StringComparer.OrdinalIgnoreCase.Equals(qualifier,target.Sheet))return true;
                    continue;
                }
                if(ch=='[' || ch==']' || ch=='#' || ch=='!')return true;
                if(char.IsLetter(ch) || ch=='_' || ch=='\\' || ch=='$')
                {
                    var start=i++;
                    while(i<text.Length && (char.IsLetterOrDigit(text[i]) || text[i]=='_' || text[i]=='.' || text[i]=='\\' || text[i]=='$'))i++;
                    var word=text.Substring(start,i-start); var next=i;while(next<text.Length && char.IsWhiteSpace(text[next]))next++;
                    if(next<text.Length && text[next]=='!')
                    { if(StringComparer.OrdinalIgnoreCase.Equals(word,target.Sheet))return true; i=next+1;continue; }
                    if(next<text.Length && text[next]=='(')
                    { var function=word.ToUpperInvariant(); if(function=="INDIRECT" || function=="OFFSET" || !FunctionCatalog.HasKnownDependencies(function))return true;continue; }
                    if(!IsCell(word) && !word.Equals("TRUE",StringComparison.OrdinalIgnoreCase) && !word.Equals("FALSE",StringComparison.OrdinalIgnoreCase))return true;
                    continue;
                }
                if(ch==':')
                {
                    var next=i+1;
                    while(next<text.Length && (char.IsLetterOrDigit(text[next]) || char.IsWhiteSpace(text[next]) || text[next]=='_' || text[next]=='.' || text[next]=='$'))next++;
                    if(next<text.Length && (text[next]=='!' || text[next]=='\''))return true;
                }
                if(!char.IsDigit(ch) && !char.IsWhiteSpace(ch) && "=+-*/^&%(),;:{}<>.@".IndexOf(ch)<0)return true;
                i++;
            }
            return false;
        }
        private static bool IsCell(string token)
        {
            var i=token[0]=='$'?1:0;var column=0;var letters=0;
            while(i<token.Length && char.ToUpperInvariant(token[i])>='A' && char.ToUpperInvariant(token[i])<='Z')
            { column=column*26+char.ToUpperInvariant(token[i++])-'A'+1; if(++letters>3)return false; }
            if(letters==0 || column>16384)return false;
            if(i<token.Length && token[i]=='$')i++;
            var row=0;var digits=0;
            while(i<token.Length && token[i]>='0' && token[i]<='9') { row=row*10+token[i++]-'0';if(++digits>7)return false; }
            return i==token.Length && digits>0 && row>0 && row<=1048576;
        }
    }
}
