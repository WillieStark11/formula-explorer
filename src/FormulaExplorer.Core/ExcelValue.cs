using System;
using System.Runtime.InteropServices;

namespace FormulaExplorer.Core
{
    public static class ExcelValue
    {
        public static bool IsError(object? value) => value is ErrorWrapper || value is int code && ((uint)code & 0xFFFF0000U) == 0x800A0000U;
        public static int ErrorCode(object? value) => value is ErrorWrapper wrapper ? wrapper.ErrorCode : value is int code ? code : 0;
        public static ErrorWrapper Error(string text)
        {
            var names = new[] { "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CONNECT!", "#BLOCKED!", "#UNKNOWN!", "#FIELD!", "#CALC!" };
            var codes = new[] { 2000, 2007, 2015, 2023, 2029, 2036, 2042, 2045, 2046, 2047, 2048, 2049, 2050 };
            var index = Array.FindIndex(names, name => StringComparer.OrdinalIgnoreCase.Equals(name, text)); return new ErrorWrapper(unchecked((int)0x800A0000) | (index < 0 ? 2015 : codes[index]));
        }
        public static string ErrorText(object? value)
        {
            switch (ErrorCode(value) & 0xFFFF)
            {
                case 2000: return "#NULL!";
                case 2007: return "#DIV/0!";
                case 2015: return "#VALUE!";
                case 2023: return "#REF!";
                case 2029: return "#NAME?";
                case 2036: return "#NUM!";
                case 2042: return "#N/A";
                case 2045: return "#SPILL!";
                case 2046: return "#CONNECT!";
                case 2047: return "#BLOCKED!";
                case 2048: return "#UNKNOWN!";
                case 2049: return "#FIELD!";
                case 2050: return "#CALC!";
                default: return "#ERROR!";
            }
        }
    }
}
