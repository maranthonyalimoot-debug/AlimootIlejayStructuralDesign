// StepContractTests.cs - every step keeps the Shared contract (see Shared.cs and IStep.cs).
// Port of tests/test_step_contract.py, adapted to C#.
//
// For each step in StepList.All() it checks:
//     1. every Needs / Writes name is a real Shared property (not UserInputs, which is always there),
//        and no name is in both lists; every Title is different;
//     2. every Needs name is written by an EARLIER step (so "Run step N first" works);
// and it READS THE STEP'S SOURCE FILE (src/SeismicWizard.Core/Steps/<ClassName>.cs, without
// running it) and finds every
//     shared.Name = ...        shared.Name[...] = ...       shared.Name ??= ...    (a write)
//     shared.Name              anything else                                   (a read)
// to check that:
//     3. a step WRITES only properties in its Writes list,
//     4. a step READS only properties in Needs, its own Writes, or its documented optional
//        properties (OptionalReads below); an optional property it reads must also be named in
//        the comment at the top of the step file.
// Comments are left out of the scan. The step's Shared parameter must be called `shared`.
//
// While the steps are still placeholders (empty Needs / Writes, no code) every test passes; the
// same tests check the real steps once they are merged.

using System.Reflection;
using System.Text.RegularExpressions;

namespace SeismicWizard.Tests;

public class StepContractTests
{
    // Properties a step may read although they are not in its Needs (written only sometimes, or
    // by a later step). They must also be named in the step file's header comment.
    // Same list as OPTIONAL_READS in test_step_contract.py, with the C# property names.
    private static readonly Dictionary<string, string[]> OptionalReads = new()
    {
        ["Step01MassSource"] = new[] { nameof(Shared.PatternStoryRange) },
        ["Step03SeismicParameters"] = new[] { nameof(Shared.RsCases) },
        ["Step04BaseShear"] = new[] { nameof(Shared.EccentricitySteps), nameof(Shared.PatternStoryRange),
                                      nameof(Shared.SeismicWeightByPattern_kN) },
        ["Step05Irregularity"] = new[] { nameof(Shared.EccentricitySteps), nameof(Shared.RsCases) },
        ["Step06RsScaling"] = new[] { nameof(Shared.DynamicRequired) },
        ["Step07Drift"] = new[] { nameof(Shared.EtabsBaseShear_kN), nameof(Shared.EccentricitySteps),
                                  nameof(Shared.DynamicRequired), nameof(Shared.PatternStoryRange) },
        ["Step08Pdelta"] = new[] { nameof(Shared.StoryMass_ton), nameof(Shared.EccentricitySteps) },
        ["Step11LoadCombinations"] = new[] { nameof(Shared.RedundancyRho), nameof(Shared.DynamicRequired) },
    };

    // Always there (made by the window), so every step may read it. Never in Needs / Writes.
    private const string AlwaysThere = nameof(Shared.UserInputs);

    // ================================================================= the steps, one test each
    /// <summary>The class name of every step, e.g. "Step02Modal" (xUnit runs each test once per name).</summary>
    public static IEnumerable<object[]> StepNames()
    {
        foreach (IStep step in StepList.All())
        {
            yield return new object[] { step.GetType().Name };
        }
    }

    private static IStep StepCalled(string className)
    {
        foreach (IStep step in StepList.All())
        {
            if (step.GetType().Name == className)
            {
                return step;
            }
        }
        throw new InvalidOperationException($"No step class {className} in StepList.All()");
    }

    private static string[] OptionalReadsOf(string className)
    {
        return OptionalReads.TryGetValue(className, out string[]? names) ? names : Array.Empty<string>();
    }

    private static bool IsSharedProperty(string name)
    {
        return typeof(Shared).GetProperty(name, BindingFlags.Public | BindingFlags.Instance) != null;
    }

    // ================================================================= 1. names
    [Theory]
    [MemberData(nameof(StepNames))]
    public void Needs_and_Writes_are_real_Shared_properties(string className)
    {
        IStep step = StepCalled(className);
        foreach (string name in step.Needs.Concat(step.Writes))
        {
            Assert.True(IsSharedProperty(name), $"{className}: '{name}' is not a property of Shared");
            Assert.True(name != AlwaysThere, $"{className}: {AlwaysThere} is always there; do not list it");
        }
    }

    [Theory]
    [MemberData(nameof(StepNames))]
    public void No_name_is_in_both_Needs_and_Writes(string className)
    {
        IStep step = StepCalled(className);
        foreach (string name in step.Needs)
        {
            Assert.False(step.Writes.Contains(name), $"{className}: '{name}' is in Needs AND Writes");
        }
    }

    [Fact]
    public void Every_title_is_different()
    {
        List<string> titles = new();
        foreach (IStep step in StepList.All())
        {
            Assert.False(titles.Contains(step.Title), $"Two steps have the title '{step.Title}'");
            titles.Add(step.Title);
        }
    }

    [Fact]
    public void Optional_reads_are_real_properties_and_not_in_Needs()
    {
        foreach (KeyValuePair<string, string[]> entry in OptionalReads)
        {
            IStep step = StepCalled(entry.Key);                  // a renamed step class is found here
            foreach (string name in entry.Value)
            {
                Assert.True(IsSharedProperty(name), $"OptionalReads: '{name}' is not a property of Shared");
                Assert.False(step.Needs.Contains(name), $"{entry.Key}: '{name}' is optional, so not in Needs");
            }
        }
    }

    // ================================================================= 2. order
    [Fact]
    public void Every_Needs_name_is_written_by_an_earlier_step()
    {
        List<string> writtenSoFar = new();
        foreach (IStep step in StepList.All())
        {
            foreach (string name in step.Needs)
            {
                Assert.True(writtenSoFar.Contains(name),
                    $"{step.GetType().Name} needs '{name}', but no earlier step writes it");
            }
            writtenSoFar.AddRange(step.Writes);
        }
    }

    // ================================================================= 3. and 4. the source scan
    [Theory]
    [MemberData(nameof(StepNames))]
    public void Step_writes_only_its_Writes(string className)
    {
        IStep step = StepCalled(className);
        string code = SourceScan.CodeWithoutComments(ReadStepSource(className));
        foreach (string name in SourceScan.WrittenNames(code))
        {
            Assert.True(step.Writes.Contains(name),
                $"{className} writes shared.{name} but Writes = [{string.Join(", ", step.Writes)}]");
        }
    }

    [Theory]
    [MemberData(nameof(StepNames))]
    public void Step_reads_only_Needs_Writes_and_documented_optional_properties(string className)
    {
        IStep step = StepCalled(className);
        string source = ReadStepSource(className);
        string code = SourceScan.CodeWithoutComments(source);
        string header = SourceScan.HeaderComment(source);
        string[] optional = OptionalReadsOf(className);

        foreach (string name in SourceScan.ReadNames(code))
        {
            if (name == AlwaysThere || step.Needs.Contains(name) || step.Writes.Contains(name))
            {
                continue;
            }
            Assert.True(optional.Contains(name),
                $"{className} reads shared.{name}, which is not in Needs, Writes or OptionalReads");
            Assert.True(header.Contains(name),
                $"{className} reads the optional shared.{name}: name it in the comment at the top of the file");
        }
    }

    [Theory]
    [MemberData(nameof(StepNames))]
    public void Shared_parameter_is_called_shared(string className)
    {
        // The scan looks for "shared." - a parameter with another name would hide reads and writes.
        string code = SourceScan.CodeWithoutComments(ReadStepSource(className));
        foreach (string name in SourceScan.SharedParameterNames(code))
        {
            Assert.True(name == "shared", $"{className}: call the Shared parameter 'shared', not '{name}'");
        }
    }

    // ================================================================= the scanner checks itself
    [Fact]
    public void Scanner_finds_reads_and_writes_in_made_up_code()
    {
        string source = string.Join("\n",
            "// Step99Example.cs - optional: PatternStoryRange",
            "using System;",
            "public StepResult Run(IModel model, Shared shared)",
            "{",
            "    shared.Hn_m = 12.0;",
            "    shared.Patterns[\"design_x\"] = \"EX\";",
            "    shared.Ax ??= new();",
            "    if (shared.DriftMaxDcr == 2.0 && shared.ModalSum != null) { }",
            "    double w = shared.SeismicWeightW_kN!.Value;   // shared.PdeltaThetaMax = 1 (a comment)",
            "    /* shared.RedundancyRho = null; */",
            "    string text = shared.UserInputs.StructuralSystem;",
            "}");
        string code = SourceScan.CodeWithoutComments(source);

        List<string> written = SourceScan.WrittenNames(code);
        Assert.Equal(new List<string> { "Hn_m", "Patterns", "Ax" }, written);

        List<string> read = SourceScan.ReadNames(code);
        Assert.Contains("DriftMaxDcr", read);              // == is a comparison, not a write
        Assert.Contains("ModalSum", read);                 // != too
        Assert.Contains("SeismicWeightW_kN", read);
        Assert.DoesNotContain("PdeltaThetaMax", read);     // only in a // comment
        Assert.DoesNotContain("RedundancyRho", read);      // only in a /* */ comment

        Assert.Contains("PatternStoryRange", SourceScan.HeaderComment(source));
        Assert.Equal(new List<string> { "shared" }, SourceScan.SharedParameterNames(code));
    }

    // ================================================================= finding the step files
    /// <summary>The text of src/SeismicWizard.Core/Steps/&lt;className&gt;.cs.</summary>
    private static string ReadStepSource(string className)
    {
        string path = Path.Combine(StepsFolder(), className + ".cs");
        Assert.True(File.Exists(path), $"Step file not found: {path} (the file name must be the class name)");
        return File.ReadAllText(path);
    }

    /// <summary>Walk up from the test program folder (bin/...) to the folder with SeismicWizard.sln.</summary>
    private static string StepsFolder()
    {
        DirectoryInfo? folder = new(AppContext.BaseDirectory);
        while (folder != null && !File.Exists(Path.Combine(folder.FullName, "SeismicWizard.sln")))
        {
            folder = folder.Parent;
        }
        Assert.True(folder != null, "SeismicWizard.sln not found above " + AppContext.BaseDirectory);
        return Path.Combine(folder!.FullName, "src", "SeismicWizard.Core", "Steps");
    }
}

/// <summary>
/// Finds "shared.Name" in C# source text with regular expressions (patterns of text).
/// Simple on purpose: it does not understand C#, it only looks at the text.
/// </summary>
public static class SourceScan
{
    // shared.Name   -> the name is group 1
    private static readonly Regex SharedUse = new(@"\bshared\.([A-Za-z_]\w*)");

    // shared.Name = ..., shared.Name[...] = ..., shared.Name ??= ..., shared.Name += ...
    // but NOT shared.Name == ... and NOT shared.Name => ...
    private static readonly Regex SharedWrite = new(@"\bshared\.([A-Za-z_]\w*)\s*(?:\[[^\]]*\]\s*)?(?:\?\?|[+\-*/])?=(?![=>])");

    // "Shared something," or "Shared something)" -> a parameter of type Shared
    private static readonly Regex SharedParameter = new(@"\bShared\s+([A-Za-z_]\w*)\s*[,)]");

    /// <summary>The source without // comments and /* */ comments (so commented-out code is not counted).</summary>
    public static string CodeWithoutComments(string source)
    {
        string withoutBlocks = Regex.Replace(source, @"/\*.*?\*/", " ", RegexOptions.Singleline);
        List<string> lines = new();
        foreach (string line in withoutBlocks.Split('\n'))
        {
            int commentStart = line.IndexOf("//", StringComparison.Ordinal);
            lines.Add(commentStart >= 0 ? line.Substring(0, commentStart) : line);
        }
        return string.Join("\n", lines);
    }

    /// <summary>The comment lines at the very top of the file (before the first line of code).</summary>
    public static string HeaderComment(string source)
    {
        List<string> header = new();
        foreach (string line in source.Split('\n'))
        {
            string trimmed = line.Trim();
            if (trimmed.StartsWith("//"))
            {
                header.Add(trimmed);
            }
            else if (trimmed != "")
            {
                break;
            }
        }
        return string.Join("\n", header);
    }

    /// <summary>Every Shared property written in the code, each once, in order.</summary>
    public static List<string> WrittenNames(string code)
    {
        return UniqueGroupOne(SharedWrite, code);
    }

    /// <summary>Every Shared property used in the code (read or written), each once, in order.</summary>
    public static List<string> ReadNames(string code)
    {
        return UniqueGroupOne(SharedUse, code);
    }

    /// <summary>The names of all parameters of type Shared.</summary>
    public static List<string> SharedParameterNames(string code)
    {
        return UniqueGroupOne(SharedParameter, code);
    }

    private static List<string> UniqueGroupOne(Regex pattern, string code)
    {
        List<string> names = new();
        foreach (Match match in pattern.Matches(code))
        {
            string name = match.Groups[1].Value;
            if (!names.Contains(name))
            {
                names.Add(name);
            }
        }
        return names;
    }
}
