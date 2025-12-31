using System;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Text;
using System.Xml;
using Microsoft.Office.Word.Server.Service;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the collection of settings used for all conversions within a single conversion job.</summary>
[DataContract(Namespace = "http://schemas.microsoft.com/office/server/word/2009/08/conversionJobSettings")]
public sealed class ConversionJobSettings
{
	internal delegate void ReceiveSetting(string name, IConvertible value);

	private RevisionState? m_revisionState;

	private MarkupTypes? m_markupView;

	private bool? m_updateFields;

	private bool? m_embedFonts;

	private bool? m_subsetEmbeddedFonts;

	private bool? m_doNotEmbedSystemFonts;

	private CompatibilityMode? m_compatMode;

	private bool? m_addThumbnail;

	private FixedFormatSettings m_fixedFormatSettings;

	private SaveFormat? m_outputFormat;

	private SaveBehavior? m_outputSaveBehavior;

	private string m_defaultLanguageId;

	private bool m_locked;

	[DataMember(EmitDefaultValue = false)]
	internal string DefaultLanguageId
	{
		get
		{
			return m_defaultLanguageId;
		}
		set
		{
			ThrowIfLocked();
			CultureInfo defaultLanguage = ((!string.IsNullOrEmpty(value)) ? new CultureInfo(value) : null);
			DefaultLanguage = defaultLanguage;
		}
	}

	/// <summary>Gets or sets a value that indicates the revision view state for converted documents.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.RevisionState" /> value.</value>
	/// <remarks>The default value for this setting is <c>Final</c>.</remarks>
	[DataMember]
	public RevisionState RevisionState
	{
		get
		{
			return m_revisionState ?? RevisionState.FinalShowingMarkup;
		}
		set
		{
			ThrowIfLocked();
			m_revisionState = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the markup visibility state for converted documents.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.MarkupTypes" /> value.</value>
	/// <remarks>The default value for this setting is <c>Comments | Ink | Text | Formatting</c>.</remarks>
	[DataMember]
	public MarkupTypes MarkupView
	{
		get
		{
			return m_markupView ?? (MarkupTypes.Comments | MarkupTypes.Ink | MarkupTypes.Text | MarkupTypes.Formatting);
		}
		set
		{
			ThrowIfLocked();
			m_markupView = value;
		}
	}

	/// <summary>Gets or sets a value that indicates whether fields in the document should be updated during conversion.</summary>
	/// <value>If <c>true</c>, fields are automatically updated during conversion. Otherwise, fields are not automatically updated during conversion.</value>
	/// <remarks>The default value for this setting is <c>false</c>.</remarks>
	[DataMember]
	public bool UpdateFields
	{
		get
		{
			return m_updateFields ?? false;
		}
		set
		{
			ThrowIfLocked();
			m_updateFields = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the language used when resolving any language-dependent content within the document.</summary>
	/// <value>If this value is <c>null</c>, the default language of the site on which the document is stored is used.</value>
	/// <remarks>The default value for this setting is <c>null</c>.</remarks>
	public CultureInfo DefaultLanguage
	{
		get
		{
			if (string.IsNullOrEmpty(m_defaultLanguageId))
			{
				return null;
			}
			return new CultureInfo(m_defaultLanguageId);
		}
		set
		{
			ThrowIfLocked();
			if (value == null)
			{
				m_defaultLanguageId = null;
			}
			else
			{
				m_defaultLanguageId = value.Name;
			}
		}
	}

	/// <summary>Gets or sets a value that indicates if fonts used by the document are saved as part of the output file.</summary>
	/// <value>If <c>true</c>, embeds fonts within the output file. Otherwise, fonts are not embedded.</value>
	/// <remarks>The default value for this setting is <c>false</c>.</remarks>
	[DataMember]
	public bool EmbedFonts
	{
		get
		{
			return m_embedFonts ?? false;
		}
		set
		{
			ThrowIfLocked();
			m_embedFonts = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if only those characters required by the document are included in the embedded font. Ignored unless the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings.EmbedFonts" /> property is <c>true</c>.</summary>
	/// <value>If <c>true</c>, only characters required by the document are included in the embedded font. Otherwise, the entire font is embedded.</value>
	/// <remarks>The default value for this setting is <c>false</c>.</remarks>
	[DataMember]
	public bool SubsetEmbeddedFonts
	{
		get
		{
			return m_subsetEmbeddedFonts ?? false;
		}
		set
		{
			ThrowIfLocked();
			m_subsetEmbeddedFonts = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if common (web safe) fonts should be included in the output file. Ignored unless the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings.EmbedFonts" /> property is <c>true</c>.</summary>
	/// <value>If <c>true</c>, fonts considered common are not embedded in the file. Otherwise, all fonts used in the document, including common fonts, are embedded.</value>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	[DataMember]
	public bool DoNotEmbedSystemFonts
	{
		get
		{
			return m_doNotEmbedSystemFonts ?? true;
		}
		set
		{
			ThrowIfLocked();
			m_doNotEmbedSystemFonts = !value;
		}
	}

	/// <summary>Gets or sets a value that indicates the compatibility mode for the output file.</summary>
	/// <value>A <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings.CompatibilityMode" /> value specifying the compatibility mode for the output file. Ignored if the output file type does not support the specified compatibility mode.</value>
	/// <remarks>The default value for this setting is <c>MaintainCurrentSetting</c>.</remarks>
	[DataMember]
	public CompatibilityMode CompatibilityMode
	{
		get
		{
			return m_compatMode ?? CompatibilityMode.MaintainCurrentSetting;
		}
		set
		{
			ThrowIfLocked();
			m_compatMode = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if the output document is saved with an preview thumbnail. Ignored if the output file type does not support thumbnails.</summary>
	/// <value>If <c>true</c>, a thumbnail is added to the output file. Otherwise, no thumbnail is added.</value>
	/// <remarks>The default value for this setting is <c>false</c>.</remarks>
	[DataMember]
	public bool AddThumbnail
	{
		get
		{
			return m_addThumbnail ?? false;
		}
		set
		{
			ThrowIfLocked();
			m_addThumbnail = value;
		}
	}

	/// <summary>Gets the collection of settings that are specific to fixed format output. Ignored if the output file type is not a fixed file format.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.FixedFormatSettings" /> object.</value>
	[DataMember(EmitDefaultValue = false)]
	public FixedFormatSettings FixedFormatSettings
	{
		get
		{
			if (m_fixedFormatSettings == null)
			{
				m_fixedFormatSettings = new FixedFormatSettings(m_locked);
			}
			return m_fixedFormatSettings;
		}
		private set
		{
			m_fixedFormatSettings = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the output file format for the conversion job.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.SaveFormat" /> value.</value>
	/// <remarks>The default value for this setting is <c>Automatic</c>.</remarks>
	[DataMember(EmitDefaultValue = false)]
	public SaveFormat OutputFormat
	{
		get
		{
			return m_outputFormat ?? SaveFormat.Automatic;
		}
		set
		{
			ThrowIfLocked();
			m_outputFormat = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the behavior when the output file for a conversion already exists.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.SaveBehavior" /> value.</value>
	/// <remarks>The default value for this setting is <c>AppendIfPossible</c>.</remarks>
	[DataMember]
	public SaveBehavior OutputSaveBehavior
	{
		get
		{
			return m_outputSaveBehavior ?? SaveBehavior.AppendIfPossible;
		}
		set
		{
			ThrowIfLocked();
			m_outputSaveBehavior = value;
		}
	}

	internal bool Locked
	{
		get
		{
			return m_locked;
		}
		set
		{
			m_locked = value;
			if (m_fixedFormatSettings != null)
			{
				m_fixedFormatSettings.Locked = value;
			}
		}
	}

	private void ThrowIfLocked()
	{
		if (m_locked)
		{
			throw new InvalidOperationException(ResourceHelper.GetString(LocStringId.OmConversionJobLocked));
		}
	}

	internal void EnumerateSettings(string outputFile, ReceiveSetting receiveSetting)
	{
		receiveSetting("WordServicesConversion", true);
		receiveSetting("outputFile", outputFile);
		receiveSetting("wordRevisionState", (int)RevisionState);
		receiveSetting("wordMarkupView", (int)MarkupView);
		receiveSetting("wordUpdateFields", UpdateFields);
		if (DefaultLanguage != null)
		{
			receiveSetting("wordDefaultLanguage", DefaultLanguage.LCID);
			receiveSetting("lcid", DefaultLanguage.LCID);
		}
		else
		{
			receiveSetting("lcid", CultureInfo.CurrentUICulture.LCID);
		}
		receiveSetting("wordEmbedFonts", EmbedFonts);
		receiveSetting("wordSubsetEmbeddedFonts", SubsetEmbeddedFonts);
		receiveSetting("wordDoNotIncludeSystemFonts", DoNotEmbedSystemFonts);
		receiveSetting("wordCompatibilityMode", (int)CompatibilityMode);
		receiveSetting("wordAddThumbnail", AddThumbnail);
		receiveSetting("wordFixedFormatOutputQuality", (int)FixedFormatSettings.OutputQuality);
		receiveSetting("wordFixedFormatBookmarks", (int)FixedFormatSettings.Bookmarks);
		receiveSetting("wordFixedFormatIncludeDocumentProperties", FixedFormatSettings.IncludeDocumentProperties);
		receiveSetting("wordFixedFormatIncludeDocumentStructure", FixedFormatSettings.IncludeDocumentStructure);
		receiveSetting("wordFixedFormatUsePDFA", FixedFormatSettings.UsePDFA);
		receiveSetting("wordFixedFormatBitmapEmbeddedFonts", FixedFormatSettings.BitmapEmbeddedFonts);
		receiveSetting("wordBalloonState", (int)FixedFormatSettings.BalloonState);
		SaveFormat saveFormat = OutputFormat;
		if (saveFormat == SaveFormat.Automatic)
		{
			receiveSetting("wordSaveFormatAutomatic", true);
			saveFormat = WordServiceFormats.GetSaveFormatFromExtension(Path.GetExtension(outputFile));
		}
		receiveSetting("wordSaveFormat", (int)saveFormat);
		receiveSetting("wordSaveBehavior", (int)OutputSaveBehavior);
	}

	/// <summary>Initialize a new instance of the <see cref="T:Microsoft.Office.Word.Server.Conversions.ConversionJobSettings" /> class, using the service's default settings.</summary>
	public ConversionJobSettings()
	{
	}

	internal static ConversionJobSettings CreateFromXml(string xml)
	{
		using StringReader input = new StringReader(xml);
		using XmlReader reader = XmlReader.Create(input);
		DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ConversionJobSettings));
		ConversionJobSettings conversionJobSettings = (ConversionJobSettings)dataContractSerializer.ReadObject(reader);
		conversionJobSettings.Locked = true;
		return conversionJobSettings;
	}

	internal string ToXml()
	{
		using StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlWriterSettings xmlWriterSettings = new XmlWriterSettings();
		xmlWriterSettings.Encoding = Encoding.Unicode;
		xmlWriterSettings.OmitXmlDeclaration = true;
		using (XmlWriter writer = XmlWriter.Create(stringWriter, xmlWriterSettings))
		{
			DataContractSerializer dataContractSerializer = new DataContractSerializer(typeof(ConversionJobSettings));
			dataContractSerializer.WriteObject(writer, this);
		}
		return stringWriter.ToString();
	}
}
