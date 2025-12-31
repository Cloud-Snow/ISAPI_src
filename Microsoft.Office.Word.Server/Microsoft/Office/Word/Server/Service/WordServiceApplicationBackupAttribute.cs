using System;
using Microsoft.Office.ConversionServices.Service;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>For internal use only. Represents backup and restore behavior for the service application.</summary>
[AttributeUsage(AttributeTargets.Class, AllowMultiple = false, Inherited = false)]
public sealed class WordServiceApplicationBackupAttribute : ConversionServiceApplicationBackupAttribute
{
}
