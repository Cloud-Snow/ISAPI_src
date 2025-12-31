using System;
using System.Runtime.Serialization;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the collection of settings used for settings specific to fixed format output.</summary>
[DataContract(Namespace = "http://schemas.microsoft.com/office/server/word/2009/08/conversionJobSettings")]
public sealed class FixedFormatSettings
{
	private FixedFormatQuality? m_outputQuality;

	private FixedFormatBookmark? m_bookmarks;

	private bool? m_includeDocumentProperties;

	private bool? m_includeDocumentStructure;

	private bool? m_usePDFA;

	private bool? m_bitmapEmbeddedFonts;

	private BalloonState? m_balloonState;

	private bool m_locked;

	/// <summary>Gets or sets a value that indicates the output quality.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.FixedFormatQuality" /> value.</value>
	/// <remarks>The default value for this setting is <c>Standard</c>.</remarks>
	[DataMember]
	public FixedFormatQuality OutputQuality
	{
		get
		{
			return m_outputQuality ?? FixedFormatQuality.Standard;
		}
		set
		{
			ThrowIfLocked();
			m_outputQuality = value;
		}
	}

	/// <summary>Gets or sets a value that indicates how bookmarks are saved into the output file.</summary>
	/// <value>A <see cref="T:Microsoft.Office.Word.Server.Conversions.FixedFormatBookmark" /> value.</value>
	/// <remarks>The default value for this setting is <c>None</c>.</remarks>
	[DataMember]
	public FixedFormatBookmark Bookmarks
	{
		get
		{
			return m_bookmarks ?? FixedFormatBookmark.None;
		}
		set
		{
			ThrowIfLocked();
			m_bookmarks = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if document properties are saved to the output file.</summary>
	/// <value>If <c>true</c>, document properties are saved to the output file. Otherwise, no document properties are saved to the output file.</value>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	[DataMember]
	public bool IncludeDocumentProperties
	{
		get
		{
			return m_includeDocumentProperties ?? true;
		}
		set
		{
			ThrowIfLocked();
			m_includeDocumentProperties = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if document structure tags are saved to the output file.</summary>
	/// <value>If <c>true</c>, document structure tags are saved to the output file. Otherwise, document structure tags are not saved to the output file.</value>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	[DataMember]
	public bool IncludeDocumentStructure
	{
		get
		{
			return m_includeDocumentStructure ?? true;
		}
		set
		{
			ThrowIfLocked();
			m_includeDocumentStructure = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if PDF output should use the PDF/A format.</summary>
	/// <value>If <c>true</c>, PDF output uses the PDF/A format.</value>
	/// <remarks>The default value for this setting is <c>false</c>.</remarks>
	[DataMember]
	public bool UsePDFA
	{
		get
		{
			return m_usePDFA ?? false;
		}
		set
		{
			ThrowIfLocked();
			m_usePDFA = value;
		}
	}

	/// <summary>Gets or sets a value that indicates if fonts are bitmapped and included in the output file when they cannot be embedded.</summary>
	/// <value>If <c>true</c>, fonts are bitmapped and included in the output file when they cannot be embedded. Otherwise, fonts that cannot be embedded are not included in the output file.</value>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	[DataMember]
	public bool BitmapEmbeddedFonts
	{
		get
		{
			return m_bitmapEmbeddedFonts ?? true;
		}
		set
		{
			ThrowIfLocked();
			m_bitmapEmbeddedFonts = value;
		}
	}

	/// <summary>Gets or sets a value that indicates the visibility of markup balloons in the output file.</summary>
	/// <value>A <see cref="P:Microsoft.Office.Word.Server.Conversions.FixedFormatSettings.BalloonState" /> value.</value>
	/// <remarks>The default value for this setting is <c>OnlyCommentsAndFormatting</c>.</remarks>
	[DataMember]
	public BalloonState BalloonState
	{
		get
		{
			return m_balloonState ?? BalloonState.OnlyCommentsAndFormatting;
		}
		set
		{
			ThrowIfLocked();
			m_balloonState = value;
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
		}
	}

	private void ThrowIfLocked()
	{
		if (m_locked)
		{
			throw new InvalidOperationException(ResourceHelper.GetString(LocStringId.OmConversionJobLocked));
		}
	}

	internal FixedFormatSettings(bool locked)
	{
		m_locked = locked;
	}
}
