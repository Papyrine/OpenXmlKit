global using System.Globalization;
global using System.Text.RegularExpressions;
global using System.Xml.Linq;
global using DocumentFormat.OpenXml;
global using DocumentFormat.OpenXml.Packaging;
global using OpenXmlKit;

// OpenXmlKit.Word and the SDK's Wordprocessing namespace both own Document, Paragraph, Run, Table,
// Color, Font and Style, so neither is imported here. A test of the Word API imports OpenXmlKit.Word
// and reaches the SDK through W; a test under Streaming imports the SDK namespace it writes with.
// Consumers that would rather keep the bare SDK names can set OpenXmlKitAliases in their project
// instead and get prefixed aliases for these types: see buildTransitive/OpenXmlKit.props.
global using W = DocumentFormat.OpenXml.Wordprocessing;
global using System.Text;
global using DocumentFormat.OpenXml.Validation;
global using TUnit.Assertions.Enums;
global using System.IO.Compression;
global using System.IO.Packaging;
global using System.Runtime.CompilerServices;
global using OpenXmlKit.Streaming;
