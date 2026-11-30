# Third-party notices

Formula Explorer is an independent implementation. It does not contain Arixcel code,
assets or binaries and is not affiliated with Arixcel. Microsoft Excel is required
and is licensed separately by Microsoft.

| Component | Version | License/source |
|---|---|---|
| Excel-DNA AddIn / Integration | 1.9.0 | zlib; https://github.com/Excel-DNA/ExcelDna |
| ClosedXML.Parser | 2.0.0 | MIT; https://github.com/ClosedXML/ClosedXML.Parser |
| Microsoft.Data.Sqlite / Core | 8.0.22 | MIT; https://github.com/dotnet/efcore |
| SQLitePCLRaw bundle / core / provider / native package | 2.1.6 | Apache-2.0; https://github.com/ericsink/SQLitePCL.raw |
| SQLite native engine | bundled in SQLitePCLRaw 2.1.6 | public domain; https://sqlite.org/copyright.html |
| System.Memory | 4.5.4 | MIT; .NET Foundation and Contributors |
| System.Buffers | 4.5.1 | MIT; .NET Foundation and Contributors |
| System.Numerics.Vectors | 4.5.0 | MIT; .NET Foundation and Contributors |
| System.Runtime.CompilerServices.Unsafe | 4.5.3 | MIT; .NET Foundation and Contributors |

License texts and original notices are in the `licenses` directory. The packages
above are used unmodified. The adapter, index, user interface and commands are
Formula Explorer code. Microsoft.NETFramework.ReferenceAssemblies 1.0.3 is a
build-only dependency and is not distributed in the portable payload.

The add-in embeds the COM type information it uses from the Excel primary
interop assembly supplied with Microsoft Office on the build machine.
Microsoft Excel runs these calls on the user's computer.
