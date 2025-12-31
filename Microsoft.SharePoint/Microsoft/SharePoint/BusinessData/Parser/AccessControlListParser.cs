using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Xml;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.BusinessData.Parser;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal static class AccessControlListParser
{
	internal static IAccessControlList ReadXml(XmlReader xmlReader, ParseContext context, bool skip)
	{
		while (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.IsEmptyElement && xmlReader.Name.Equals("AccessControlList"))
		{
			xmlReader.Read();
			return null;
		}
		if (xmlReader.Name.Equals("AccessControlList"))
		{
			IAccessControlList accessControlList = null;
			if (!skip)
			{
				accessControlList = new BdcAccessControlList();
			}
			if (xmlReader.ReadToDescendant("AccessControlEntry"))
			{
				do
				{
					string attribute = xmlReader.GetAttribute("Principal");
					BdcRights rights = ReadRights(xmlReader);
					if (!skip)
					{
						string identityName = BdcAccessControlList.TranslateFriendlyStringToEncodedClaimUsingContext(attribute, context);
						IAccessControlEntry ace = new IndividualAccessControlEntry(identityName, attribute, rights);
						accessControlList.Add(ace);
					}
				}
				while (xmlReader.Name.Equals("AccessControlEntry") && xmlReader.NodeType == XmlNodeType.Element);
			}
			xmlReader.Read();
			return accessControlList;
		}
		return null;
	}

	private static BdcRights ReadRights(XmlReader xmlReader)
	{
		BdcRights bdcRights = BdcRights.None;
		if (xmlReader.Name.Equals("AccessControlEntry"))
		{
			xmlReader.ReadToDescendant("Right");
			do
			{
				string attribute = xmlReader.GetAttribute("BdcRight");
				BdcRights bdcRights2 = (BdcRights)Enum.Parse(typeof(BdcRights), attribute);
				bdcRights |= bdcRights2;
				xmlReader.Read();
				if (xmlReader.Name.Equals("Right") && xmlReader.NodeType == XmlNodeType.EndElement)
				{
					xmlReader.Read();
				}
			}
			while (xmlReader.Name.Equals("Right") && xmlReader.NodeType == XmlNodeType.Element);
			if (xmlReader.Name.Equals("AccessControlEntry") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		return bdcRights;
	}

	internal static IList<Pair<IAccessControlList, string>> ReadSlicedXml(XmlReader xmlReader, bool skip, ParseContext context)
	{
		IList<Pair<IAccessControlList, string>> list = new List<Pair<IAccessControlList, string>>();
		while (xmlReader.NodeType != XmlNodeType.Element && xmlReader.NodeType != XmlNodeType.EndElement && !xmlReader.EOF)
		{
			xmlReader.Read();
			xmlReader.MoveToContent();
		}
		if (xmlReader.IsEmptyElement && xmlReader.Name.Equals("AccessControlList"))
		{
			xmlReader.Read();
			return null;
		}
		if (xmlReader.Name.Equals("AccessControlList"))
		{
			if (xmlReader.ReadToDescendant("AccessControlEntry"))
			{
				do
				{
					string attribute = xmlReader.GetAttribute("Principal");
					string attribute2 = xmlReader.GetAttribute("Slice");
					BdcRights rights = ReadRights(xmlReader);
					if (!skip)
					{
						string identityName = BdcAccessControlList.TranslateFriendlyStringToEncodedClaimUsingContext(attribute, context);
						IAccessControlEntry ace = new IndividualAccessControlEntry(identityName, attribute, rights);
						getAcl(list, attribute2).Add(ace);
					}
				}
				while (xmlReader.Name.Equals("AccessControlEntry") && xmlReader.NodeType == XmlNodeType.Element);
			}
			xmlReader.Read();
		}
		return list;
	}

	private static IAccessControlList getAcl(IList<Pair<IAccessControlList, string>> listOfAcls, string slice)
	{
		foreach (Pair<IAccessControlList, string> listOfAcl in listOfAcls)
		{
			if (listOfAcl.Second == slice)
			{
				return listOfAcl.First;
			}
		}
		BdcAccessControlList bdcAccessControlList = new BdcAccessControlList();
		Pair<IAccessControlList, string> item = new Pair<IAccessControlList, string>(bdcAccessControlList, slice);
		listOfAcls.Add(item);
		return bdcAccessControlList;
	}
}
