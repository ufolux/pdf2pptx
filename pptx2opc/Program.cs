using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;

namespace pdf2flatopc;

internal static class Program
{
    private static int Main(string[] args)
    {
        if (args.Length < 1)
        {
            PrintUsage();
            return 1;
        }

        var command = args[0].ToLowerInvariant();

        try
        {
            return command switch
            {
                "to-flatopc" => ConvertToFlatOpc(args),
                "to-pptx" => ConvertToPptx(args),
                "to-flatopc-slides" => ConvertSlidesToFlatOpc(args),
                "help" or "-h" or "--help" => PrintHelpAndExit(),
                _ => UnknownCommand(command)
            };
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            return 1;
        }
    }

    private static int ConvertToFlatOpc(string[] args)
    {
        if (args.Length != 3)
        {
            Console.Error.WriteLine("to-flatopc requires exactly 2 arguments: <input.pptx> <output.xml>");
            return 1;
        }

        var inputPath = Path.GetFullPath(args[1]);
        var outputPath = Path.GetFullPath(args[2]);

        EnsureFileExists(inputPath, "Input PPTX");
        EnsureParentDirectoryExists(outputPath);

        using var presentation = PresentationDocument.Open(inputPath, false);
        var flatOpcDocument = presentation.ToFlatOpcDocument();
        flatOpcDocument.Save(outputPath);

        Console.WriteLine($"Converted PPTX -> Flat OPC: {inputPath} -> {outputPath}");
        return 0;
    }

    private static int ConvertSlidesToFlatOpc(string[] args)
    {
        if (args.Length != 3)
        {
            Console.Error.WriteLine("to-flatopc-slides requires exactly 2 arguments: <input.pptx> <output-directory>");
            return 1;
        }

        var inputPath = Path.GetFullPath(args[1]);
        var outputDirectory = Path.GetFullPath(args[2]);

        EnsureFileExists(inputPath, "Input PPTX");
        EnsureDirectoryExists(outputDirectory);

        using var sourcePresentation = PresentationDocument.Open(inputPath, false);
        var sourceSlideIds = GetSlideIds(sourcePresentation).ToList();

        if (sourceSlideIds.Count == 0)
        {
            throw new InvalidOperationException("Input presentation has no slides.");
        }

        var baseName = Path.GetFileNameWithoutExtension(inputPath);

        for (var i = 0; i < sourceSlideIds.Count; i++)
        {
            var slideNumber = i + 1;
            var currentRelationId = sourceSlideIds[i].RelationshipId?.Value;

            if (string.IsNullOrWhiteSpace(currentRelationId))
            {
                throw new InvalidOperationException($"Slide #{slideNumber} has no relationship id.");
            }

            var tempPath = Path.Combine(Path.GetTempPath(), $"pdf2flatopc-{Guid.NewGuid():N}.pptx");
            File.Copy(inputPath, tempPath, overwrite: true);

            try
            {
                using var tempPresentation = PresentationDocument.Open(tempPath, true);
                KeepOnlyOneSlide(tempPresentation, currentRelationId);

                var outputPath = Path.Combine(outputDirectory, $"{baseName}.slide-{slideNumber:D3}.flatopc.xml");
                var flatOpc = tempPresentation.ToFlatOpcDocument();
                flatOpc.Save(outputPath);

                Console.WriteLine($"Wrote slide {slideNumber}/{sourceSlideIds.Count}: {outputPath}");
            }
            finally
            {
                if (File.Exists(tempPath))
                {
                    File.Delete(tempPath);
                }
            }
        }

        return 0;
    }

    private static void KeepOnlyOneSlide(PresentationDocument presentation, string keepRelationshipId)
    {
        var presentationPart = presentation.PresentationPart
            ?? throw new InvalidOperationException("PresentationPart is missing.");

        var slideIdList = presentationPart.Presentation.SlideIdList
            ?? throw new InvalidOperationException("SlideIdList is missing.");

        var slideIds = slideIdList.Elements<SlideId>().ToList();

        foreach (var slideId in slideIds)
        {
            var relationId = slideId.RelationshipId?.Value;
            if (string.IsNullOrWhiteSpace(relationId))
            {
                continue;
            }

            if (relationId.Equals(keepRelationshipId, StringComparison.Ordinal))
            {
                continue;
            }

            var part = presentationPart.GetPartById(relationId);
            presentationPart.DeletePart(part);
            slideId.Remove();
        }

        presentationPart.Presentation.Save();
    }

    private static IReadOnlyList<SlideId> GetSlideIds(PresentationDocument presentation)
    {
        var presentationPart = presentation.PresentationPart
            ?? throw new InvalidOperationException("PresentationPart is missing.");

        var slideIdList = presentationPart.Presentation.SlideIdList
            ?? throw new InvalidOperationException("SlideIdList is missing.");

        return slideIdList.Elements<SlideId>().ToList();
    }

    private static int ConvertToPptx(string[] args)
    {
        if (args.Length != 3)
        {
            Console.Error.WriteLine("to-pptx requires exactly 2 arguments: <input.xml> <output.pptx>");
            return 1;
        }

        var inputPath = Path.GetFullPath(args[1]);
        var outputPath = Path.GetFullPath(args[2]);

        EnsureFileExists(inputPath, "Input Flat OPC XML");
        EnsureParentDirectoryExists(outputPath);

        var flatOpcDocument = XDocument.Load(inputPath, LoadOptions.PreserveWhitespace);

        if (File.Exists(outputPath))
        {
            File.Delete(outputPath);
        }

        using var presentation = PresentationDocument.FromFlatOpcDocument(flatOpcDocument, outputPath, isEditable: false);

        Console.WriteLine($"Converted Flat OPC -> PPTX: {inputPath} -> {outputPath}");
        return 0;
    }

    private static void EnsureFileExists(string path, string description)
    {
        if (!File.Exists(path))
        {
            throw new FileNotFoundException($"{description} not found: {path}");
        }
    }

    private static void EnsureParentDirectoryExists(string outputPath)
    {
        var parent = Path.GetDirectoryName(outputPath);

        if (string.IsNullOrWhiteSpace(parent))
        {
            throw new InvalidOperationException($"Could not determine output directory for: {outputPath}");
        }

        Directory.CreateDirectory(parent);
    }

    private static void EnsureDirectoryExists(string directoryPath)
    {
        Directory.CreateDirectory(directoryPath);
    }

    private static int UnknownCommand(string command)
    {
        Console.Error.WriteLine($"Unknown command: {command}");
        PrintUsage();
        return 1;
    }

    private static int PrintHelpAndExit()
    {
        PrintUsage();
        return 0;
    }

    private static void PrintUsage()
    {
        Console.WriteLine("Flat OPC <-> PPTX CLI");
        Console.WriteLine();
        Console.WriteLine("Usage:");
        Console.WriteLine("  dotnet run -- to-flatopc <input.pptx> <output.xml>");
        Console.WriteLine("  dotnet run -- to-pptx <input.xml> <output.pptx>");
        Console.WriteLine("  dotnet run -- to-flatopc-slides <input.pptx> <output-directory>");
        Console.WriteLine();
        Console.WriteLine("Commands:");
        Console.WriteLine("  to-flatopc         Convert a .pptx presentation package to Flat OPC XML");
        Console.WriteLine("  to-pptx            Convert Flat OPC XML back to .pptx");
        Console.WriteLine("  to-flatopc-slides  Export each slide as an individual Flat OPC XML file");
    }
}
