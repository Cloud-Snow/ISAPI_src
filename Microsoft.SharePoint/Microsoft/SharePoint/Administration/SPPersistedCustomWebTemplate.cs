using System;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Represents a custom Web template that is persisted.</summary>
[Guid("AAFADADF-8FD8-4E78-B0B5-80B37E755068")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPPersistedCustomWebTemplate : SPPersistedObject
{
	[Persisted]
	private SPPersistedFile m_templateImage;

	[Persisted]
	private uint m_LocaleId;

	[Persisted]
	private int m_templateId;

	[Persisted]
	private string m_strTitle;

	[Persisted]
	private string m_strDescription;

	[Persisted]
	private int m_globalId;

	[Persisted]
	private string m_strFileOnly;

	private string m_strFileName;

	/// <summary>Gets the file name of the custom Web template, without the path.</summary>
	/// <returns>A string that contains the file name of the template, without the path.</returns>
	public string FileName => m_strFileOnly;

	/// <summary>Gets the template file that contains the cab image of this template.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Administration.SPPersistedFile" /> object that represents the template file that contains the cab image of this template.</returns>
	public SPPersistedFile TemplateImage => m_templateImage;

	/// <summary>Gets the name of the custom Web template.</summary>
	/// <returns>A string that contains the name of the template.</returns>
	public new string Name => "_GLOBAL_#" + GlobalId.ToString(CultureInfo.InvariantCulture);

	/// <summary>Gets the locale identifier of the custom Web template.</summary>
	/// <returns>An unsigned 32-bit integer that indicates the locale identifier of the template, which, for English, is 1033.</returns>
	public uint LocaleId => m_LocaleId;

	/// <summary>Gets the global ID of the custom Web template.</summary>
	/// <returns>A 32-bit integer that indicates the global ID of the template.</returns>
	public int GlobalId => m_globalId;

	/// <summary>Gets the ID of the custom Web template.</summary>
	/// <returns>A 32-bit integer that indicates the Web template ID.</returns>
	public int TemplateId => m_templateId;

	/// <summary>Gets the display name of the custom Web template.</summary>
	/// <returns>A string that contains the display name of the custom Web template.</returns>
	public string Title
	{
		get
		{
			return m_strTitle;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentNullException("value");
			}
			m_strTitle = value;
		}
	}

	/// <summary>Gets the description of the custom Web template.</summary>
	/// <returns>A string that contains the description of the custom Web template.</returns>
	public string Description
	{
		get
		{
			return m_strDescription;
		}
		set
		{
			m_strDescription = value;
		}
	}

	public SPPersistedCustomWebTemplate()
	{
	}

	internal SPPersistedCustomWebTemplate(SPPersistedObject parent, int globalCount, int tempId, string strTitle, string strDescription, string strTemplateImageFilepath, uint LocaleId)
		: base(strTitle + LocaleId.ToString(CultureInfo.InvariantCulture), parent)
	{
		m_globalId = globalCount;
		m_templateId = tempId;
		m_strTitle = strTitle;
		m_strDescription = strDescription;
		m_LocaleId = LocaleId;
		m_strFileName = strTemplateImageFilepath;
		m_strFileOnly = Path.GetFileName(m_strFileName);
		if (!File.Exists(strTemplateImageFilepath))
		{
			throw new SPException(SPResource.GetString("CannotParseWebTemplateFile", strTemplateImageFilepath));
		}
		m_templateImage = new SPPersistedFile(strTemplateImageFilepath, parent);
	}

	/// <summary>Updates the persisted file so that it exists in the configuration database when Windows SharePoint Services creates the entry for this template.</summary>
	public override void Update()
	{
		bool wasCreated = base.WasCreated;
		try
		{
			if (!wasCreated)
			{
				TemplateImage.Update();
			}
		}
		catch (Exception)
		{
			throw new SPException(SPResource.GetString("DuplicateWebTemplate", FileName));
		}
		try
		{
			base.Update();
		}
		catch (Exception)
		{
			try
			{
				Delete();
			}
			catch (Exception)
			{
			}
			throw new SPException(SPResource.GetString("DuplicateWebTemplate2", Title, LocaleId));
		}
	}

	/// <summary>Deletes the custom Web template but first deletes its persisted file.</summary>
	public override void Delete()
	{
		base.Delete();
		if (m_templateImage != null)
		{
			m_templateImage.Delete();
			m_templateImage = null;
		}
	}

	/// <summary>Returns a culture-invariant string that represents the current custom Web template.</summary>
	/// <returns>A culture-invariant string that represents the template.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		string text = string.Format(CultureInfo.InvariantCulture, "{0} - %LCID%{1} - %GTID%{2} - %TMPLID%{3}", Title, LocaleId, Name, TemplateId);
		if (Description.Length > 0)
		{
			text += string.Format(CultureInfo.InvariantCulture, "\r\n     {0}", new object[1] { Description });
		}
		return text + string.Format(CultureInfo.InvariantCulture, "\r\n\r\n");
	}
}
