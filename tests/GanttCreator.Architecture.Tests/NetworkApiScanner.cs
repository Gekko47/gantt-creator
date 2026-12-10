using System.Globalization;
using System.Reflection;
using System.Reflection.Emit;
using System.Runtime.InteropServices;
using System.Runtime.Loader;
using System.Text.Json;

namespace GanttCreator.Architecture.Tests;

/// <summary>
/// One forbidden network surface found by <see cref="NetworkApiScanner"/>.
/// <see cref="Kind"/> is <c>reference</c>, <c>il</c>, or <c>pinvoke</c>.
/// </summary>
internal sealed record NetworkApiFinding(string AssemblyPath, string Kind, string Member);

/// <summary>
/// The result of one scan. <see cref="AssertClean"/> is the guard rule: a
/// finding, a warning, or a skipped type is a failure. A scanner warning is
/// never a clean pass, so a partially loaded assembly cannot report "no
/// findings" by omission.
/// </summary>
internal sealed record NetworkApiScanResult(
    IReadOnlyList<NetworkApiFinding> Findings,
    IReadOnlyList<string> Warnings,
    int TypesRead,
    int TypesSkipped)
{
    /// <summary>
    /// Throws when the scan found a forbidden surface, recorded a warning, or
    /// skipped a type. The message names every finding, warning, and skip.
    /// </summary>
    internal void AssertClean()
    {
        if (Findings.Count == 0 && Warnings.Count == 0 && TypesSkipped == 0)
        {
            return;
        }

        var findings = Findings.Count == 0
            ? "none"
            : string.Join("; ", Findings.Select(f => $"[{f.Kind}] {f.AssemblyPath}: {f.Member}"));
        var warnings = Warnings.Count == 0 ? "none" : string.Join("; ", Warnings);

        throw new InvalidOperationException(
            "Network API scan failed the offline guard " +
            $"({Findings.Count} finding(s), {Warnings.Count} warning(s), {TypesSkipped} skipped type(s)). " +
            $"Findings: {findings}. Warnings: {warnings}.");
    }
}

/// <summary>
/// R9.8 standing offline guard. Scans a compiled assembly without executing
/// any of its code and without loading a native library: the reference-level
/// rule reads <see cref="Assembly.GetReferencedAssemblies"/>, the IL-level
/// rule walks the method bodies and resolves every call-family metadata token
/// with <see cref="Module.ResolveMethod(int, Type[], Type[])"/>, and the
/// P/Invoke rule reads <see cref="DllImportAttribute"/>.
/// </summary>
internal static class NetworkApiScanner
{
    // Forbidden assembly references, matched as a simple-name prefix
    // (ordinal, case-insensitive). Closed list: changes require a written
    // reason in docs/work-items/R9.8-offline-audit.md.
    private static readonly string[] ForbiddenAssemblyPrefixes =
    [
        "System.Net.Http",
        "System.Net.Requests",
        "System.Net.WebClient",
        "System.Net.Sockets",
        "System.Net.NetworkInformation",
        "System.Net.Security",
        "System.Net.WebSockets",
        "System.Net.Mail",
        "System.Net.PeerToPeer",
    ];

    // Forbidden type full-name prefixes, matched against the declaring type
    // of a resolved call-family member. System.Net.Primitives is deliberately
    // not a forbidden reference (it carries non-network primitives); its
    // network types are caught here.
    private static readonly string[] ForbiddenTypePrefixes =
    [
        "System.Net.Http.",
        "System.Net.WebClient",
        "System.Net.WebRequest",
        "System.Net.HttpWebRequest",
        "System.Net.WebResponse",
        "System.Net.Sockets.",
        "System.Net.Dns",
        "System.Net.IPAddress",
        "System.Net.IPEndPoint",
        "System.Net.NetworkInformation.",
        "System.Net.Security.",
        "System.Net.WebSockets.",
        "System.Net.Mail.",
        "System.Net.PeerToPeer.",
    ];

    // Forbidden P/Invoke modules, matched case-insensitively.
    private static readonly string[] ForbiddenNativeModules =
    [
        "wininet.dll",
        "winhttp.dll",
        "ws2_32.dll",
        "mswsock.dll",
        "urlmon.dll",
        "dnsapi.dll",
    ];

    private static readonly Dictionary<short, OperandType> OperandTypesByOpCode = BuildOperandTypes();

    // The four call-family opcodes whose operand is a method token. `ldftn`
    // is a two-byte opcode (0xFE 0x06).
    private const short CallOpcode = 0x28;
    private const short CallVirtOpcode = 0x6F;
    private const short NewObjOpcode = 0x73;
    private const short LdFtnOpcode = unchecked((short)0xFE06);

    private const byte TwoBytePrefix = 0xFE;

    internal static NetworkApiScanResult Scan(string assemblyPath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(assemblyPath);

        var fullPath = Path.GetFullPath(assemblyPath);
        if (!File.Exists(fullPath))
        {
            if (Directory.Exists(fullPath))
            {
                throw new DirectoryNotFoundException(
                    $"The network API scan expects an assembly file, but '{fullPath}' is a directory.");
            }

            throw new FileNotFoundException(
                $"The network API scan could not find the assembly '{fullPath}'. " +
                "Build the solution before running the architecture tests.",
                fullPath);
        }

        var findings = new List<NetworkApiFinding>();
        var warnings = new List<string>();
        int typesRead = 0;
        int typesSkipped = 0;

        // An assembly that cannot be loaded at all is a test failure, so the
        // load is deliberately not wrapped. The scan context resolves the
        // assemblies beside the scanned file and the shipped dependency root
        // (the AddIn output beside the XLL), and is unloaded afterwards.
        var loadContext = new ScanLoadContext(fullPath, DependencyProbeDirectories());
        try
        {
            var assembly = loadContext.LoadFromAssemblyPath(fullPath);
            findings.AddRange(ScanReferences(assembly.GetReferencedAssemblies()));

            foreach (var type in ReadTypes(assembly, fullPath, warnings, ref typesSkipped))
            {
                typesRead++;

                MethodBase[] methods;
                try
                {
                    methods = ReadMethods(type);
                }
                catch (Exception ex) when (ex is TypeLoadException or FileNotFoundException or ArgumentException)
                {
                    warnings.Add(
                        $"{fullPath}: type {Describe(type)} could not be resolved: " +
                        $"{ex.GetType().Name}: {ex.Message}");
                    typesSkipped++;
                    continue;
                }

                foreach (var method in methods)
                {
                    // Only a method flagged PinvokeImpl carries a DllImport
                    // attribute. Gating on the flag keeps the scanner from
                    // parsing every method's attributes (which would resolve
                    // unrelated attribute assemblies such as Excel-DNA).
                    if (method.Attributes.HasFlag(MethodAttributes.PinvokeImpl)
                        && method.GetCustomAttribute<DllImportAttribute>(inherit: false) is { } dllImport
                        && IsForbiddenNativeModule(dllImport.Value))
                    {
                        findings.Add(new NetworkApiFinding(
                            fullPath,
                            "pinvoke",
                            $"{Describe(method.DeclaringType)}.{method.Name} -> {dllImport.Value}"));
                    }

                    ScanMethodIl(fullPath, method, findings, warnings);
                }
            }
        }
        finally
        {
            loadContext.Unload();
        }

        return new NetworkApiScanResult(findings, warnings, typesRead, typesSkipped);
    }

    /// <summary>
    /// The reference-level rule, exposed for the planted-reference positive
    /// control. A referenced simple name equal to or starting with a forbidden
    /// assembly name is a finding.
    /// </summary>
    internal static IReadOnlyList<NetworkApiFinding> ScanReferences(IReadOnlyList<AssemblyName> references)
    {
        ArgumentNullException.ThrowIfNull(references);

        var findings = new List<NetworkApiFinding>();
        foreach (var reference in references)
        {
            var name = reference.Name;
            if (string.IsNullOrEmpty(name))
            {
                continue;
            }

            foreach (var prefix in ForbiddenAssemblyPrefixes)
            {
                if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    findings.Add(new NetworkApiFinding(string.Empty, "reference", name));
                    break;
                }
            }
        }

        return findings;
    }

    private static IReadOnlyList<string> DependencyProbeDirectories()
    {
        // A library's bin does not copy its package assemblies, so SkiaSharp
        // and the Office PIAs exist only beside the AddIn. The AddIn output is
        // the shipped dependency root and is probed after the scanned
        // assembly's own directory. A missing build cannot hide a finding: the
        // scan then fails to resolve a signature and reports it.
        try
        {
            var addInPath = ShippedAssemblyLocator.Locate("GanttCreator.AddIn.dll");
            var directory = Path.GetDirectoryName(addInPath);
            return directory is null ? [] : [directory];
        }
        catch (DirectoryNotFoundException)
        {
            return [];
        }
    }

    private static Type[] ReadTypes(
        Assembly assembly,
        string assemblyPath,
        List<string> warnings,
        ref int typesSkipped)
    {
        Type[] types;
        try
        {
            types = assembly.GetTypes();
        }
        catch (ReflectionTypeLoadException ex)
        {
            // Fail closed: every non-null type is still scanned, every null
            // entry is named and counted, and the partial load itself is a
            // warning so a loader failure can never produce a clean pass.
            warnings.Add(
                $"{assemblyPath}: ReflectionTypeLoadException while enumerating types: {DescribeLoaderException(ex)}");

            var readable = new List<Type>(ex.Types.Length);
            for (int i = 0; i < ex.Types.Length; i++)
            {
                var type = ex.Types[i];
                if (type is null)
                {
                    warnings.Add($"{assemblyPath}: type at index {i} could not be loaded.");
                    typesSkipped++;
                }
                else
                {
                    readable.Add(type);
                }
            }

            types = readable.ToArray();
        }

        return types;
    }

    private static MethodBase[] ReadMethods(Type type)
    {
        const BindingFlags Flags = BindingFlags.Public | BindingFlags.NonPublic
            | BindingFlags.Instance | BindingFlags.Static | BindingFlags.DeclaredOnly;

        var methods = new List<MethodBase>();
        methods.AddRange(type.GetMethods(Flags));
        methods.AddRange(type.GetConstructors(Flags));
        if (type.TypeInitializer is { } typeInitializer)
        {
            methods.Add(typeInitializer);
        }

        return methods.ToArray();
    }

    private static void ScanMethodIl(
        string assemblyPath,
        MethodBase method,
        List<NetworkApiFinding> findings,
        List<string> warnings)
    {
        MethodBody? body;
        try
        {
            body = method.GetMethodBody();
        }
        catch (InvalidOperationException)
        {
            // An open generic type or method definition has no runtime method
            // body; the IL is not reachable through this API. This is not a
            // skipped type: the definition was read, and the assembly-level
            // reference rule still covers a forbidden assembly reached from
            // such a method.
            return;
        }

        var il = body?.GetILAsByteArray();
        if (il is null || il.Length == 0)
        {
            return;
        }

        var module = method.Module;
        var typeArguments = method.DeclaringType?.GetGenericArguments() ?? Type.EmptyTypes;
        var methodArguments = method.IsGenericMethod ? method.GetGenericArguments() : Type.EmptyTypes;

        int index = 0;
        while (index < il.Length)
        {
            short opCodeValue;
            int opCodeLength;
            if (il[index] == TwoBytePrefix)
            {
                if (index + 1 >= il.Length)
                {
                    return;
                }

                opCodeValue = unchecked((short)(0xFE00 | il[index + 1]));
                opCodeLength = 2;
            }
            else
            {
                opCodeValue = il[index];
                opCodeLength = 1;
            }

            if (!OperandTypesByOpCode.TryGetValue(opCodeValue, out OperandType operandType))
            {
                // An unknown opcode means the walk cannot continue reliably.
                return;
            }

            int operandStart = index + opCodeLength;
            if (!TryGetOperandLength(il, operandStart, operandType, out int operandLength))
            {
                return;
            }

            if (opCodeValue is CallOpcode or CallVirtOpcode or NewObjOpcode or LdFtnOpcode)
            {
                if (operandType != OperandType.InlineMethod)
                {
                    return;
                }

                ResolveCallToken(
                    assemblyPath,
                    method,
                    module,
                    BitConverter.ToInt32(il, operandStart),
                    typeArguments,
                    methodArguments,
                    findings,
                    warnings);
            }

            index = operandStart + operandLength;
        }
    }

    private static void ResolveCallToken(
        string assemblyPath,
        MethodBase method,
        Module module,
        int token,
        Type[] typeArguments,
        Type[] methodArguments,
        List<NetworkApiFinding> findings,
        List<string> warnings)
    {
        // A token that does not name a method or constructor is deliberately
        // ignored without a warning (field and string tokens share the same
        // byte pattern); only a method token that fails to resolve is a
        // warning.
        if (!NamesAMethod(token))
        {
            return;
        }

        MethodBase? resolved;
        try
        {
            resolved = module.ResolveMethod(token, typeArguments, methodArguments);
        }
        catch (Exception ex) when (ex is TypeLoadException or FileNotFoundException or ArgumentException)
        {
            warnings.Add(
                $"{assemblyPath}: call-family token 0x{token.ToString("X8", CultureInfo.InvariantCulture)} " +
                $"in {Describe(method.DeclaringType)}.{method.Name} could not be resolved: " +
                $"{ex.GetType().Name}: {ex.Message}");
            return;
        }

        if (resolved?.DeclaringType?.FullName is not { } declaringType)
        {
            return;
        }

        if (IsForbiddenType(declaringType))
        {
            findings.Add(new NetworkApiFinding(assemblyPath, "il", $"{declaringType}.{resolved.Name}"));
        }
    }

    private static Dictionary<short, OperandType> BuildOperandTypes()
    {
        // The runtime's own opcode table is the authority for instruction
        // lengths, so the walk cannot drift from the IL definition.
        var operandTypes = new Dictionary<short, OperandType>();
        foreach (var field in typeof(OpCodes).GetFields(BindingFlags.Public | BindingFlags.Static))
        {
            if (field.GetValue(null) is not OpCode opCode)
            {
                continue;
            }

            operandTypes[opCode.Value] = opCode.OperandType;
        }

        return operandTypes;
    }

    private static bool TryGetOperandLength(
        byte[] il,
        int operandStart,
        OperandType operandType,
        out int length)
    {
        length = operandType switch
        {
            OperandType.InlineNone => 0,
            OperandType.ShortInlineI or OperandType.ShortInlineVar or OperandType.ShortInlineBrTarget => 1,
            OperandType.InlineVar => 2,
            OperandType.InlineI or OperandType.InlineBrTarget or OperandType.InlineField
                or OperandType.InlineMethod or OperandType.InlineSig or OperandType.InlineString
                or OperandType.InlineTok or OperandType.InlineType or OperandType.ShortInlineR => 4,
            OperandType.InlineI8 or OperandType.InlineR => 8,
            OperandType.InlineSwitch => InlineSwitchLength(il, operandStart),
            _ => -1,
        };

        return length >= 0 && operandStart + (long)length <= il.Length;
    }

    private static int InlineSwitchLength(byte[] il, int operandStart)
    {
        if (operandStart + sizeof(int) > il.Length)
        {
            return -1;
        }

        int targetCount = BitConverter.ToInt32(il, operandStart);
        if (targetCount < 0)
        {
            return -1;
        }

        long length = sizeof(int) + ((long)targetCount * sizeof(int));
        return length > int.MaxValue ? -1 : (int)length;
    }

    private static bool NamesAMethod(int token)
    {
        // Metadata table ids: MethodDef 0x06, MemberRef 0x0A, MethodSpec 0x2B.
        int table = (token >> 24) & 0xFF;
        return table is 0x06 or 0x0A or 0x2B;
    }

    private static bool IsForbiddenNativeModule(string moduleName) =>
        ForbiddenNativeModules.Any(
            forbidden => string.Equals(moduleName, forbidden, StringComparison.OrdinalIgnoreCase));

    private static bool IsForbiddenType(string fullName) =>
        ForbiddenTypePrefixes.Any(prefix => fullName.StartsWith(prefix, StringComparison.Ordinal));

    private static string Describe(Type? type) => type?.FullName ?? "<unknown type>";

    private static string DescribeLoaderException(ReflectionTypeLoadException exception)
    {
        var loaderException = exception.LoaderExceptions.FirstOrDefault(e => e is not null);
        return loaderException is null
            ? exception.Message
            : $"{loaderException.GetType().Name}: {loaderException.Message}";
    }

    /// <summary>
    /// A collectible load context for one scan. It resolves dependencies from
    /// the scanned assembly's directory and the shipped dependency root, so a
    /// library bin does not need to carry the package assemblies the shipped
    /// XLL deploys.
    /// </summary>
    private sealed class ScanLoadContext : AssemblyLoadContext
    {
        private readonly string _assemblyDirectory;
        private readonly IReadOnlyList<string> _probeDirectories;
        private readonly Dictionary<string, string> _packageAssemblyPaths;

        internal ScanLoadContext(string assemblyPath, IReadOnlyList<string> probeDirectories)
            : base("GanttCreator.NetworkApiScan", isCollectible: true)
        {
            _assemblyDirectory = Path.GetDirectoryName(assemblyPath)!;
            _probeDirectories = probeDirectories;

            // A library bin does not copy its NuGet package assemblies, and the
            // XLL host supplies ExcelDna.Integration rather than the output
            // folder. The .deps.json is the shipped dependency graph, so map
            // each package runtime assembly to the NuGet global packages
            // folder. No code is executed and no native asset is loaded.
            var depsJsonPaths = new List<string> { Path.ChangeExtension(assemblyPath, ".deps.json") };
            foreach (var directory in probeDirectories)
            {
                depsJsonPaths.Add(Path.Combine(directory, "GanttCreator.AddIn.deps.json"));
            }

            _packageAssemblyPaths = ReadPackageAssemblyPaths(depsJsonPaths);
        }

        protected override Assembly? Load(AssemblyName assemblyName)
        {
            var name = assemblyName.Name;
            if (string.IsNullOrEmpty(name))
            {
                return null;
            }

            var own = Path.Combine(_assemblyDirectory, name + ".dll");
            if (File.Exists(own))
            {
                return LoadFromAssemblyPath(own);
            }

            if (_packageAssemblyPaths.TryGetValue(name, out var packagePath) && File.Exists(packagePath))
            {
                return LoadFromAssemblyPath(packagePath);
            }

            foreach (var directory in _probeDirectories)
            {
                var candidate = Path.Combine(directory, name + ".dll");
                if (File.Exists(candidate))
                {
                    return LoadFromAssemblyPath(candidate);
                }
            }

            // Framework assemblies resolve from the default context.
            return null;
        }

        private static Dictionary<string, string> ReadPackageAssemblyPaths(
            IReadOnlyList<string> depsJsonPaths)
        {
            var paths = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var globalPackages = GlobalPackagesFolder();
            if (globalPackages is null)
            {
                return paths;
            }

            foreach (var depsJsonPath in depsJsonPaths)
            {
                if (!File.Exists(depsJsonPath))
                {
                    continue;
                }

                using var document = JsonDocument.Parse(File.ReadAllText(depsJsonPath));
                var root = document.RootElement;
                if (!root.TryGetProperty("targets", out var targets)
                    || targets.ValueKind != JsonValueKind.Object
                    || !root.TryGetProperty("libraries", out var libraries))
                {
                    continue;
                }

                if (!TrySelectRuntimeTarget(targets, root, out var target))
                {
                    continue;
                }

                foreach (var library in target.EnumerateObject())
                {
                    if (!libraries.TryGetProperty(library.Name, out var libraryEntry)
                        || !libraryEntry.TryGetProperty("type", out var typeElement)
                        || !string.Equals(typeElement.GetString(), "package", StringComparison.Ordinal)
                        || !libraryEntry.TryGetProperty("path", out var pathElement)
                        || pathElement.GetString() is not { } libraryPath
                        || !library.Value.TryGetProperty("runtime", out var runtimeAssets)
                        || runtimeAssets.ValueKind != JsonValueKind.Object)
                    {
                        continue;
                    }

                    foreach (var asset in runtimeAssets.EnumerateObject())
                    {
                        var assetPath = asset.Name;
                        if (!assetPath.EndsWith(".dll", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        var simpleName = Path.GetFileNameWithoutExtension(assetPath);
                        var fullPath = Path.Combine(
                            globalPackages,
                            libraryPath.Replace('/', Path.DirectorySeparatorChar),
                            assetPath.Replace('/', Path.DirectorySeparatorChar));
                        paths.TryAdd(simpleName, fullPath);
                    }
                }
            }

            return paths;
        }

        private static bool TrySelectRuntimeTarget(
            JsonElement targets,
            JsonElement root,
            out JsonElement target)
        {
            if (root.TryGetProperty("runtimeTarget", out var runtimeTarget)
                && runtimeTarget.TryGetProperty("name", out var nameElement)
                && nameElement.GetString() is { } runtimeTargetName
                && targets.TryGetProperty(runtimeTargetName, out target))
            {
                return true;
            }

            foreach (var candidate in targets.EnumerateObject())
            {
                target = candidate.Value;
                return target.ValueKind == JsonValueKind.Object;
            }

            target = default;
            return false;
        }

        private static string? GlobalPackagesFolder()
        {
            var configured = Environment.GetEnvironmentVariable("NUGET_PACKAGES");
            if (!string.IsNullOrWhiteSpace(configured))
            {
                return configured;
            }

            var profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            return string.IsNullOrEmpty(profile) ? null : Path.Combine(profile, ".nuget", "packages");
        }
    }
}
