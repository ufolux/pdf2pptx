# pptx-flatopc-cli

A small .NET CLI for converting between `.pptx` files and Flat OPC XML using `DocumentFormat.OpenXml`.

## Requirements

- .NET SDK 10.0+ (this project currently targets `net10.0`)

## Build

```bash
dotnet build
```

## Run

From the project folder:

### Convert PPTX -> Flat OPC XML

```bash
dotnet run -- to-flatopc "/path/to/input.pptx" "/path/to/output.xml"
```

### Convert Flat OPC XML -> PPTX

```bash
dotnet run -- to-pptx "/path/to/input.xml" "/path/to/output.pptx"
```

### Export each slide to its own Flat OPC XML file

```bash
dotnet run -- to-flatopc-slides "/path/to/input.pptx" "/path/to/output-dir"
```

Output files will look like:

- `input.slide-001.flatopc.xml`
- `input.slide-002.flatopc.xml`
- ...

## Publish (optional)

If you want a standalone executable:

```bash
dotnet publish -c Release -o ./out
```

Then run:

```bash
./out/pdf2flatopc to-flatopc "/path/to/input.pptx" "/path/to/output.xml"
./out/pdf2flatopc to-pptx "/path/to/input.xml" "/path/to/output.pptx"
./out/pdf2flatopc to-flatopc-slides "/path/to/input.pptx" "/path/to/output-dir"
```
