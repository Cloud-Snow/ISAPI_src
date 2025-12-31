using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a document converter, or document transformer, that is installed in a SharePoint Web application.</summary>
[Guid("26EED503-127D-496b-9712-0BE99B799ED6")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPDocumentConverter : SPPersistedObject
{
	[Persisted]
	private Guid m_transformerId = Guid.Empty;

	[Persisted]
	private bool m_fDisplayInUI = true;

	[Persisted]
	private int m_nTimeout = 300;

	[Persisted]
	private int m_cRetries = 3;

	[Persisted]
	private int m_nMaxFileSize = NoFileSizeLimit;

	private CultureInfo m_ci = CultureInfo.InvariantCulture;

	private static int _MinTimeout = 3;

	private static int _MaxTimeout = 1800;

	private static int _MinFileSize = 1;

	private static int _MaxFileSize = 999999;

	private static int _NoFileSizeLimit = -1;

	private static int _MaxRetries = 5;

	private static string _DefaultTransformUIPage = "DocTrans.aspx";

	private SPDocumentConverterElement m_dce;

	/// <summary>Gets the minimum length of time in seconds that is required by the document converter.</summary>
	/// <returns>A 32-bit integer that indicates the minimum length of time, which by default equals 3 seconds.</returns>
	public static int MinAllowedTimeout => _MinTimeout;

	/// <summary>Gets the length of time in seconds that must expire before the conversion times out. </summary>
	/// <returns>A 32-bit integer that indicates the number or seconds before the conversion times out, which by default equals 1800 seconds.</returns>
	public static int MaxAllowedTimeout => _MaxTimeout;

	/// <summary>Gets the minimum file size in kilobytes that the document converter can handle.</summary>
	/// <returns>A 32-bit integer that indicates the minimum file size, which by default equals 1.</returns>
	public static int MinAllowedFileSize => _MinFileSize;

	/// <summary>Gets a value that indicates the maximum file size in kilobytes that can be converted.</summary>
	/// <returns>A 32-bit integer that indicates the maximum file size in kilobytes, which by default equals 999999.</returns>
	public static int MaxAllowedFileSize => _MaxFileSize;

	/// <summary>Gets a value that indicates there is no file size limit for the document converter.</summary>
	/// <returns>A 32-bit integer that indicates there is no file size limit, which by default equals -1.</returns>
	public static int NoFileSizeLimit => _NoFileSizeLimit;

	/// <summary>Gets the value that determines the minimum number of retries for the document converter.</summary>
	/// <returns>A 32-bit integer that indicates the minimum number of retries that are attempted, which by default equals 0.</returns>
	public static int MinAllowedRetries => 0;

	/// <summary>Gets the value that determines the maximum number of retries for the document converter.</summary>
	/// <returns>A 32-bit integer that indicates the maximum number of retries that are attempted, which by default equals 5.</returns>
	public static int MaxAllowedRetries => _MaxRetries;

	/// <summary>Gets the default file name of the converter page to which users navigate through the context menu.</summary>
	/// <returns>A string that contains the default file name of the converter page, which is DocTrans.aspx.</returns>
	public static string DefaultTransformUIPage => _DefaultTransformUIPage;

	/// <summary>Gets or sets the GUID for the document converter.</summary>
	/// <returns>A System.Guid that identifies the document converter.</returns>
	public Guid ConverterId
	{
		get
		{
			return m_transformerId;
		}
		set
		{
			m_transformerId = value;
		}
	}

	/// <summary>Gets the display name of converter relative to the locale.</summary>
	/// <returns>A string that indicates the display name.</returns>
	public override string DisplayName => DCE.Name;

	/// <summary>Gets the file extension of the source document that the transformer can accept. </summary>
	/// <returns>A string that contains the source file extension. </returns>
	public string ConvertFrom => DCE.From;

	/// <summary>Gets the file extension of the target document that the transformer can produce. </summary>
	/// <returns>A string that contains the target file extension.</returns>
	public string ConvertTo => DCE.To;

	/// <summary>Gets the application name of the document converter.</summary>
	/// <returns>A string that contains the name of the converter.</returns>
	public string App => DCE.App;

	/// <summary>Gets the file name of the converter page to which users navigate through the context menu.</summary>
	/// <returns>A string that indicates the file name of the converter page.</returns>
	public string ConverterUIPage
	{
		get
		{
			if (string.IsNullOrEmpty(DCE.ConverterUIPage))
			{
				return DefaultTransformUIPage;
			}
			return DCE.ConverterUIPage;
		}
	}

	/// <summary>Gets a user control that can be loaded and rendered. </summary>
	/// <returns>A string that contains the name of the control. </returns>
	public string ConverterSpecificSettingsUI => DCE.ConverterSpecificSettingsUI;

	/// <summary>Gets the URL to the per-content-type converter settings page.</summary>
	/// <returns>A string that contains the URL to the converter settings page.</returns>
	public string ConverterSettingsForContentType => DCE.ConverterSettingsForContentType;

	/// <summary>Gets or sets a Boolean value that determines whether the document transformer appears in the user interface.</summary>
	/// <returns>true to display the transformer in the user interface; otherwise, false. The default value is true.</returns>
	public bool DisplayInUI
	{
		get
		{
			return m_fDisplayInUI;
		}
		set
		{
			m_fDisplayInUI = value;
		}
	}

	/// <summary>Gets or sets the timeout length for the document converter.</summary>
	/// <returns>A 32-bit integer that specifies the timeout length, which by default equals 3.</returns>
	public int Timeout
	{
		get
		{
			return m_nTimeout;
		}
		set
		{
			if (value < MinAllowedTimeout || value > MaxAllowedTimeout)
			{
				throw new ArgumentException(SPResource.GetString("DocTransOMInvalidTimeout", MinAllowedTimeout, MaxAllowedTimeout));
			}
			m_nTimeout = value;
		}
	}

	/// <summary>Gets or sets the maximum number or retries for the document converter.</summary>
	/// <returns>A 32-bit integer that specifies the maximum number of retries.</returns>
	public int Retries
	{
		get
		{
			return m_cRetries;
		}
		set
		{
			if (value < MinAllowedRetries || value > MaxAllowedRetries)
			{
				throw new ArgumentException(SPResource.GetString("DocTransOMInvalidRetries", MinAllowedRetries, MaxAllowedRetries));
			}
			m_cRetries = value;
		}
	}

	/// <summary>Gets or sets the maximum file size in kilobytes that the document converter can handle.</summary>
	/// <returns>A 32-bit integer that indicates the maximum file size, which by default equals the default value of the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.NoFileSizeLimit" /> property, which is -1, meaning that there is no maximum file size. </returns>
	public int MaxFileSize
	{
		get
		{
			return m_nMaxFileSize;
		}
		set
		{
			if (value != NoFileSizeLimit && (value < MinAllowedFileSize || value > MaxAllowedFileSize))
			{
				throw new ArgumentException(SPResource.GetString("DocTransOMInvalidMaxFileSize", MinAllowedFileSize, MaxAllowedFileSize));
			}
			m_nMaxFileSize = value;
		}
	}

	/// <summary>Gets or sets the locale to use for the document converter settings.</summary>
	/// <returns>A System.Globalization.CultureInfo object that specifies the locale.</returns>
	public CultureInfo LanguageCulture
	{
		get
		{
			return m_ci;
		}
		set
		{
			if (m_dce != null && m_ci != value)
			{
				m_dce = null;
			}
			m_ci = value;
		}
	}

	private SPDocumentConverterElement DCE
	{
		get
		{
			if (m_dce == null)
			{
				SPElementProvider sPElementProvider = new SPElementProvider();
				List<SPDocumentConverterElement> list = sPElementProvider.QueryForDocumentConverters(base.Parent as SPWebApplication);
				if (list != null)
				{
					foreach (SPDocumentConverterElement item in list)
					{
						if (!(new Guid(item.Id) == ConverterId))
						{
							continue;
						}
						if (LanguageCulture != CultureInfo.InvariantCulture)
						{
							SPElementDefinitionCollection elementDefinitions = item.FeatureDefinition.GetElementDefinitions(LanguageCulture);
							foreach (SPElementDefinition item2 in (IEnumerable)elementDefinitions)
							{
								if (item2 is SPDocumentConverterElement sPDocumentConverterElement && new Guid(sPDocumentConverterElement.Id) == ConverterId)
								{
									m_dce = sPDocumentConverterElement;
									break;
								}
							}
						}
						else
						{
							m_dce = item;
						}
						break;
					}
				}
			}
			return m_dce;
		}
	}

	/// <summary>Verifies that the specified timeout length remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedTimeout" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedTimeout" /> properties.</summary>
	/// <returns>true if the timeout length remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedTimeout" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedTimeout" /> properties; otherwise, false.</returns>
	/// <param name="Time">A 32-bit integer that specifes the timeout length in seconds to verify.</param>
	public static bool ValidateTimeout(int Time)
	{
		if (Time >= MinAllowedTimeout)
		{
			return Time <= MaxAllowedTimeout;
		}
		return false;
	}

	/// <summary>Verifies that the specified number of retries remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedRetries" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedRetries" /> properties.</summary>
	/// <returns>true if the number of retries remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedRetries" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedRetries" /> properties; otherwise, false.</returns>
	/// <param name="RetryCount">A 32-bit integer that specifies the number of retries.</param>
	public static bool ValidateRetries(int RetryCount)
	{
		if (RetryCount >= MinAllowedRetries)
		{
			return RetryCount <= MaxAllowedRetries;
		}
		return false;
	}

	/// <summary>Verifies that the specified file size remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedFileSize" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedFileSize" /> properties.</summary>
	/// <returns>true if the file size remains within the limits set by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MinAllowedFileSize" /> and <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.MaxAllowedFileSize" /> properties; otherwise, false.</returns>
	/// <param name="Size">A 32-bit integer that specifies the file size in kilobytes.</param>
	public static bool ValidateFileSize(int Size)
	{
		if (Size >= MinAllowedFileSize)
		{
			return Size <= MaxAllowedFileSize;
		}
		return false;
	}

	/// <summary>Reserved for internal use.</summary>
	public SPDocumentConverter()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPDocumentConverter" /> class. </summary>
	/// <param name="id">A System.Guid that identifies the document converter.</param>
	/// <param name="name">A string that specifies a name for the new document converter instance.</param>
	/// <param name="parent">An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedObject" /> object that represents the parent object.</param>
	public SPDocumentConverter(Guid id, string name, SPPersistedObject parent)
		: base(name, parent, id)
	{
	}

	/// <summary>Returns a Boolean value that indicates whether the document converter supports transformation of the specified file.</summary>
	/// <returns>The value contained by the <see cref="P:Microsoft.SharePoint.Administration.SPDocumentConverter.ConvertFrom" /> property; false if no file name is specified.</returns>
	/// <param name="fileName">A string that contains the name of the file to verify.</param>
	public bool SupportsFile(string fileName)
	{
		if (fileName == null)
		{
			return false;
		}
		string text = Path.GetExtension(fileName).ToLower(CultureInfo.InvariantCulture);
		if (text.StartsWith("."))
		{
			text = text.Substring(1, text.Length - 1);
		}
		return text == ConvertFrom;
	}
}
