global using System.Globalization;
global using System.Text.RegularExpressions;
global using System.Xml.Linq;
global using DocumentFormat.OpenXml;
global using DocumentFormat.OpenXml.Packaging;
global using OpenXmlKit;
global using OpenXmlKit.Word;

// The same collision consumers hit, handled the same way. OpenXmlKit.Word and the SDK's
// Wordprocessing namespace both own Document, Paragraph, Run, Table, Color, Font and Style, so the
// SDK is reached through an alias rather than imported. Consumers that would rather keep the bare
// SDK names can set OpenXmlKitAliases in their project instead and get prefixed aliases for these
// types — see buildTransitive/OpenXmlKit.props.
global using W = DocumentFormat.OpenXml.Wordprocessing;
global using System.Text;
global using DocumentFormat.OpenXml.Validation;
global using TUnit.Assertions.Enums;

// For the tests under Streaming, which hand SDK elements to the writer and so do want the SDK's bare
// names. Each of those files is in the StreamingTests namespace with its SDK usings inside it, where
// they are looked at before the global ones here: Document is the SDK's there and this library's
// everywhere else. Moving such a using above the namespace makes every shared name ambiguous.
global using System.IO.Compression;
global using System.IO.Packaging;
global using System.Runtime.CompilerServices;
global using OpenXmlKit.Streaming;
