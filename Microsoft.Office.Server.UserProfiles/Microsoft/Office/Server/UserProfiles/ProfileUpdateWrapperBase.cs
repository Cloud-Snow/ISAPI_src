using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.UserProfiles;

internal abstract class ProfileUpdateWrapperBase
{
	private bool m_bHasGeneratedString;

	private string m_profileName;

	protected internal XmlTextWriter m_xmlUpdateCommand;

	protected internal StringBuilder m_strUpdateCommand;

	protected internal int m_nPropertyCount;

	public string ProfileName => m_profileName;

	public bool HasGeneratedString => m_bHasGeneratedString;

	internal int PropertyCount => m_nPropertyCount;

	internal ProfileUpdateWrapperBase(string profileName)
	{
		m_profileName = profileName;
		m_strUpdateCommand = new StringBuilder();
		m_xmlUpdateCommand = new XmlTextWriter(new StringWriter(m_strUpdateCommand, CultureInfo.InvariantCulture));
		m_xmlUpdateCommand.Formatting = Formatting.Indented;
		m_xmlUpdateCommand.WriteStartDocument();
		m_xmlUpdateCommand.WriteStartElement("MSPROFILE");
		m_xmlUpdateCommand.WriteStartElement("PROFILE");
		m_xmlUpdateCommand.WriteAttributeString("ProfileName", profileName);
	}

	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	internal void AddProperty(ProfileValueCollectionBase propValue, Privacy privacy)
	{
		bool flag = true;
		List<Guid?> taxonomyTermIds = propValue.GetTaxonomyTermIds();
		checked
		{
			if (propValue.ProfileSubtypeProperty.CoreProperty.IsMultivalued)
			{
				if (propValue != null)
				{
					for (int i = 0; i < propValue.Count; i++)
					{
						object propValue2 = (propValue.ProfileSubtypeProperty.CoreProperty.IsTaxonomic ? ((object)taxonomyTermIds[i]) : propValue[i]);
						WritePropertyXML(propValue.ProfileSubtypeProperty, propValue2, privacy, RemoveFlag: false);
						flag = false;
					}
				}
			}
			else if ((propValue != null && propValue.Value != null) || propValue.Privacy != Privacy.NotSet)
			{
				object propValue3 = (propValue.ProfileSubtypeProperty.CoreProperty.IsTaxonomic ? ((object)((taxonomyTermIds.Count > 0) ? taxonomyTermIds[0] : ((Guid?)null))) : propValue.Value);
				WritePropertyXML(propValue.ProfileSubtypeProperty, propValue3, privacy, RemoveFlag: false);
				flag = false;
			}
			if (flag)
			{
				WritePropertyXML(propValue.ProfileSubtypeProperty, propValue.Value, privacy, RemoveFlag: true);
			}
			m_nPropertyCount++;
		}
	}

	private void WritePropertyXML(ProfileSubtypeProperty prop, object propValue, Privacy privacy, bool RemoveFlag)
	{
		m_xmlUpdateCommand.WriteStartElement("PROPERTY");
		m_xmlUpdateCommand.WriteAttributeString("PropertyName", prop.Name);
		if (privacy != Privacy.NotSet)
		{
			XmlTextWriter xmlUpdateCommand = m_xmlUpdateCommand;
			int num = (int)privacy;
			xmlUpdateCommand.WriteAttributeString("Privacy", num.ToString(CultureInfo.InvariantCulture.NumberFormat));
		}
		if (RemoveFlag)
		{
			m_xmlUpdateCommand.WriteAttributeString("RemoveFlag", "1");
		}
		else
		{
			try
			{
				string type = prop.CoreProperty.Type;
				if (propValue == null || propValue.ToString().Length == 0)
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", string.Empty);
				}
				else if (type.IndexOf("boolean", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((bool)propValue) ? "1" : "0");
				}
				else if (type.IndexOf("date", StringComparison.OrdinalIgnoreCase) >= 0)
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((DateTime)propValue).ToString(CultureInfo.InvariantCulture.DateTimeFormat));
				}
				else if (type.Equals("float", StringComparison.OrdinalIgnoreCase))
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((double)propValue).ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				else if (type.Equals("big integer", StringComparison.OrdinalIgnoreCase))
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((long)propValue).ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				else if (type.Equals("integer", StringComparison.OrdinalIgnoreCase))
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((int)propValue).ToString(CultureInfo.InvariantCulture.NumberFormat));
				}
				else if (type.Equals("timezone", StringComparison.OrdinalIgnoreCase))
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", ((SPTimeZone)propValue).ID.ToString(CultureInfo.InvariantCulture));
				}
				else
				{
					m_xmlUpdateCommand.WriteAttributeString("PropertyValue", propValue.ToString());
				}
			}
			catch (InvalidCastException ex)
			{
				ULS.SendTraceTag(1701262439u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Error retrieving property value for property: {0}, exception: {1}.", prop.Name, ex);
				throw;
			}
			WriteSecondaryValue(prop, propValue);
		}
		m_xmlUpdateCommand.WriteEndElement();
	}

	private void WriteSecondaryValue(ProfileSubtypeProperty prop, object propValue)
	{
		if (!prop.CoreProperty.IsTaxonomic)
		{
			return;
		}
		try
		{
			if (prop == null || propValue == null || prop.CoreProperty == null)
			{
				throw new ArgumentException("ProfileBaseUpdateWrapper.WriteSecondaryValue: prop or propValue or prop.CoreProperty are null!");
			}
			Guid termId = (Guid)propValue;
			TermSet termSet = prop.CoreProperty.TermSet;
			if (termSet == null)
			{
				throw new InvalidOperationException("ProfileBaseUpdateWrapper.WriteSecondaryValue: TermSet not available for termID '" + termId.ToString() + "'.");
			}
			Term term = termSet.GetTerm(termId);
			if (term == null)
			{
				throw new InvalidOperationException("ProfileBaseUpdateWrapper.WriteSecondaryValue: Term not available for termID '" + termId.ToString() + "'.");
			}
			string name = term.Name;
			m_xmlUpdateCommand.WriteAttributeString("PropertySecondaryValue", name);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1731277680u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileBaseUpdateWrapper.WriteSecondaryValue: Error retrieving term string for term: {0}.", ex);
		}
	}

	internal string GenerateXml()
	{
		if (!m_bHasGeneratedString)
		{
			m_xmlUpdateCommand.WriteEndElement();
			m_xmlUpdateCommand.WriteEndElement();
			m_xmlUpdateCommand.Flush();
			m_xmlUpdateCommand.Close();
			m_bHasGeneratedString = true;
		}
		return m_strUpdateCommand.ToString();
	}
}
