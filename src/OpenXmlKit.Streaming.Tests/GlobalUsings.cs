// OpenXmlKit.Word is deliberately absent. These tests hand SDK elements to the writer, and the SDK's
// Wordprocessing, Spreadsheet, Presentation and Drawing namespaces share names with it and with each
// other, so each file imports the one it needs. That is also why this is not part of
// OpenXmlKit.Tests, which imports OpenXmlKit.Word everywhere.
global using System.IO.Compression;
global using System.IO.Packaging;
global using System.Runtime.CompilerServices;
global using System.Text;
global using DocumentFormat.OpenXml;
global using DocumentFormat.OpenXml.Packaging;
global using NUnit.Framework;
global using OpenXmlKit.Streaming;
