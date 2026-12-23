// OpenXmlKit.Word is imported by the files that use it rather than here: the streaming benchmarks
// import the SDK's own namespaces, which share its names.
global using BenchmarkDotNet.Attributes;
global using BenchmarkDotNet.Running;
global using DocumentFormat.OpenXml;
global using DocumentFormat.OpenXml.Packaging;
global using OpenXmlKit;
global using OpenXmlKit.Streaming;
