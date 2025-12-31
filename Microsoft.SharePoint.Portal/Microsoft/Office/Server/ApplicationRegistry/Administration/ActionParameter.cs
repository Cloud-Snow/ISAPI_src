using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using System.Xml;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel;
using Microsoft.Office.Server.ApplicationRegistry.MetadataModel.DataAccess;
using Microsoft.Office.Server.Data;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>The URL attribute of the Action object can take parameters. The ActionParameter object defines the parameters the action URL accepts.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ActionParameter : AccessControlledMetadataObject
{
	private const string SpGetActionParameterById = "proc_ar_GetActionParameterById";

	private const string SpUpdateActionParameterById = "proc_ar_UpdateActionParameterById";

	private const string SpCreateActionParameter = "proc_ar_CreateActionParameter";

	private const string SpDeleteActionParameterById = "proc_ar_DeleteActionParameterById";

	internal const string ColNameIndex = "Index";

	internal const string ColNameActionId = "ActionId";

	public const string IdOrdinalPropertyName = "IdOrdinal";

	private byte index;

	private uint actionId;

	/// <summary>Gets or sets the name for the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object.</summary>
	/// <returns>A string representing the name of the action parameter.</returns>
	public new string Name
	{
		get
		{
			return base.Name;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_BadName)), base.Id, Name, "Name", typeof(ActionParameter));
			}
			if (value.Length > 50)
			{
				throw new InvalidMetadataObjectException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_BadNameLength)), base.Id, Name, "Name", typeof(ActionParameter));
			}
			if (!Action.Entity.HasSpecificFinder())
			{
				throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_InvalidForEntity), new object[1] { Action.Entity.Name }));
			}
			View specificFinderView = Action.Entity.GetSpecificFinderView();
			TypeDescriptor typeDescriptor = null;
			foreach (TypeDescriptor field in specificFinderView.Fields)
			{
				if (field.Name.Equals(value))
				{
					typeDescriptor = field;
				}
				else
				{
					if (!field.ContainsIdentifier)
					{
						continue;
					}
					IList<TypeDescriptor> typeDescriptorsWithIdentifiers = field.GetTypeDescriptorsWithIdentifiers();
					foreach (TypeDescriptor item in typeDescriptorsWithIdentifiers)
					{
						if (item.Identifier.Entity.Id == Action.Entity.Id && item.Name.Equals(value))
						{
							typeDescriptor = item;
							break;
						}
					}
				}
			}
			if (typeDescriptor == null)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_NoField), new object[2] { Action.Name, base.Name }), "value");
			}
			bool flag = false;
			foreach (Property property in base.Properties)
			{
				if (property.Name.Equals("IdOrdinal", StringComparison.Ordinal))
				{
					flag = true;
				}
			}
			if (flag)
			{
				base.Properties.Remove("IdOrdinal");
			}
			base.Name = value;
		}
	}

	/// <summary>Gets or sets a value indicating the index of the placeholder (or "format item") in the action URL to which this parameter corresponds.</summary>
	/// <returns>A byte indicating the index.</returns>
	public byte Index
	{
		get
		{
			return index;
		}
		set
		{
			index = value;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.Action" /> object associated with the ActionParameter object.</summary>
	/// <returns>An Action object.</returns>
	public Action Action => Action.GetById(actionId);

	internal ActionParameter(string name, bool isCached, int version, byte index, uint actionId, uint id)
		: base(id, name, isCached, version)
	{
		this.actionId = actionId;
		base.Name = name;
		this.index = index;
	}

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object given its ID.</summary>
	/// <returns>An ActionParameter object.</returns>
	/// <param name="id">The ID of the ActionParameter object.</param>
	public static ActionParameter GetById(uint id)
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetActionParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlParameter sqlParameter = new SqlParameter("@MetadataObjectId", id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				return new ActionParameter((string)sqlDataReader["Name"], (bool)sqlDataReader["IsCached"], (int)sqlDataReader["Version"], (byte)sqlDataReader["Index"], Convert.ToUInt32((int)sqlDataReader["ActionId"]), id);
			}
			throw new MetadataObjectNotFoundException(typeof(ActionParameter), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_MetadataObjectNotFoundById), new object[1] { id.ToString(CultureInfo.CurrentCulture) }));
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}

	internal static ActionParameter Create(string name, bool isCached, byte index, Action action, bool resolveName)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_BadMetadataObjectName), new object[1] { "ActionParameter" }), "name");
		}
		if (name.Length > 50)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_BadNameLength), "name");
		}
		if (!action.Entity.HasSpecificFinder())
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_InvalidForEntity), new object[1] { action.Entity.Name }));
		}
		if (resolveName)
		{
			View specificFinderView = action.Entity.GetSpecificFinderView();
			TypeDescriptor typeDescriptor = null;
			foreach (TypeDescriptor field in specificFinderView.Fields)
			{
				if (field.Name.Equals(name))
				{
					typeDescriptor = field;
				}
				else
				{
					if (!field.ContainsIdentifier)
					{
						continue;
					}
					IList<TypeDescriptor> typeDescriptorsWithIdentifiers = field.GetTypeDescriptorsWithIdentifiers();
					foreach (TypeDescriptor item in typeDescriptorsWithIdentifiers)
					{
						if (item.Identifier.Entity.Id == action.Entity.Id && item.Name.Equals(name))
						{
							typeDescriptor = item;
						}
					}
				}
			}
			if (typeDescriptor == null)
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_NoField), new object[2] { action.Name, name }), "name");
			}
		}
		return CreateParameterCommon(name, isCached, index, action);
	}

	internal static ActionParameter Create(byte idOrdinal, bool isCached, byte index, Action action)
	{
		if (!action.Entity.HasSpecificFinder())
		{
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_InvalidForEntity), new object[1] { action.Entity.Name }));
		}
		TypeDescriptor identifierTypeDescriptor = GetIdentifierTypeDescriptor(action.Entity, idOrdinal);
		if (identifierTypeDescriptor == null)
		{
			throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_OrdinalInvalid), new object[2]
			{
				action.Entity.Name,
				idOrdinal
			}), "idOrdinal");
		}
		string text = ConstructParameterName(identifierTypeDescriptor.Name, idOrdinal);
		ActionParameter actionParameter = CreateParameterCommon(text, isCached, index, action);
		actionParameter.Properties.Add("IdOrdinal", idOrdinal);
		return actionParameter;
	}

	private static TypeDescriptor GetIdentifierTypeDescriptor(Entity entity, byte idOrdinal)
	{
		View specificFinderView = entity.GetSpecificFinderView();
		foreach (TypeDescriptor field in specificFinderView.Fields)
		{
			if (!field.ContainsIdentifier)
			{
				continue;
			}
			IList<TypeDescriptor> typeDescriptorsWithIdentifiers = field.GetTypeDescriptorsWithIdentifiers();
			foreach (TypeDescriptor item in typeDescriptorsWithIdentifiers)
			{
				if (item.Identifier.Entity.Id == entity.Id && item.Identifier.OrdinalNumber == idOrdinal)
				{
					return item;
				}
			}
		}
		return null;
	}

	internal static string ConstructParameterName(string typeDescriptorName, byte idOrdinal)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}[{1}]", new object[2] { typeDescriptorName, idOrdinal });
	}

	private static ActionParameter CreateParameterCommon(string name, bool isCached, byte index, Action action)
	{
		if (!action.GetAccessControlList().AccessCheck(BdcRights.Edit))
		{
			throw new AccessDeniedException(action.GetAccessControlList(), action.GetType(), action.Name);
		}
		SqlCommand sqlCommand = new SqlCommand("proc_ar_CreateActionParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		MetadataObject.CreateInternal(sqlCommand, name, isCached);
		SqlParameter sqlParameter = new SqlParameter("@ActionId", action.Id);
		sqlParameter.SqlDbType = SqlDbType.Int;
		sqlCommand.Parameters.Add(sqlParameter);
		SqlParameter sqlParameter2 = new SqlParameter("@Index", index);
		sqlParameter2.SqlDbType = SqlDbType.TinyInt;
		sqlCommand.Parameters.Add(sqlParameter2);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		uint num2 = 0u;
		switch (num)
		{
		case 0:
			num2 = Convert.ToUInt32((int)sqlCommand.Parameters["@CreatedId"].Value);
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter), objectCache: false);
			return GetById(num2);
		case -1:
			throw new DuplicateMetadataObjectException(name, "Name", typeof(ActionParameter));
		case -3:
			throw new ExceededMetadataObjectLimitException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_ExceededMetadataObjectLimit), new object[3] { 10, "ActionParameter", "Action" }));
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), typeof(Action));
		}
	}

	/// <summary>Reads an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object from the metadata database overwriting the current value of the fields of the object with whatever was present in the database.</summary>
	public override void Read()
	{
		SqlCommand sqlCommand = new SqlCommand("proc_ar_GetActionParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		ReadInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		SqlDataReader sqlDataReader = null;
		try
		{
			sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.Read())
			{
				version = (int)sqlDataReader["Version"];
				Name = (string)sqlDataReader["Name"];
				base.IsCached = (bool)sqlDataReader["IsCached"];
				Index = (byte)sqlDataReader["Index"];
				if (actionId != Convert.ToUInt32((int)sqlDataReader["ActionId"]))
				{
					throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_DirectDbAccess), new object[2] { "Action", "ActionParameter" }));
				}
				return;
			}
			throw new MetadataObjectNotFoundException(typeof(ActionParameter), string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_MetadataObjectNotFoundById), new object[1] { base.Id.ToString(CultureInfo.CurrentCulture) }));
		}
		finally
		{
			sqlDataReader?.Close();
		}
	}

	/// <summary>Updates the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object in the database.</summary>
	public override void Update()
	{
		FormDigestWrapper.ValidateFormDigest();
		base.Update();
		SqlCommand sqlCommand = new SqlCommand("proc_ar_UpdateActionParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		UpdateInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case 0:
			version = (int)sqlCommand.Parameters["@Version"].Value;
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter), objectCache: true);
			break;
		case -1:
			throw new DuplicateMetadataObjectException(Name, "Name", GetType());
		case -2:
			throw new MetadataObjectNotFoundException(GetType(), "Id=" + base.Id);
		case -6:
			throw new ConcurrentModificationException(base.Id, GetType());
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), GetType());
		}
	}

	/// <param name="sqlCmd"></param>
	protected override void UpdateInternal(SqlCommand sqlCmd)
	{
		base.UpdateInternal(sqlCmd);
		SqlParameter sqlParameter = new SqlParameter("@Index", index);
		sqlParameter.SqlDbType = SqlDbType.TinyInt;
		sqlCmd.Parameters.Add(sqlParameter);
	}

	/// <summary>Deletes an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.Action" /> object.</summary>
	public override void Delete()
	{
		FormDigestWrapper.ValidateFormDigest();
		base.Delete();
		SqlCommand sqlCommand = new SqlCommand("proc_ar_DeleteActionParameterById");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		DeleteInternal(sqlCommand);
		SqlSession sqlSession = SqlSessionProvider.Instance().GetSqlSession();
		sqlSession.ExecuteNonQuery(sqlCommand);
		int num = (int)sqlCommand.Parameters["@ErrorCode"].Value;
		switch (num)
		{
		case -2:
			throw new MetadataObjectNotFoundException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_MetadataObjectNotFound), new object[3]
			{
				"ActionParameter",
				Name,
				base.Id.ToString(CultureInfo.CurrentCulture)
			}), GetType(), "Id=" + base.Id.ToString(CultureInfo.CurrentCulture));
		case -6:
			throw new ConcurrentModificationException(base.Id, GetType());
		default:
			throw new MetadataException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_Admin_GenericSqlError), new object[1] { num }), GetType());
		case 0:
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter), objectCache: false);
			AbstractMaterializer.DistributedCacheInvalidate(typeof(Microsoft.Office.Server.ApplicationRegistry.MetadataModel.ActionParameter), objectCache: true);
			break;
		}
	}

	/// <param name="xmlReader">The xmlReader object to be merged. </param>
	/// <param name="context">The parse context.</param>
	/// <param name="action">The parent Action object.</param>
	/// <param name="packageContents">One of the PackageContents enumeration values.</param>
	public static ActionParameter MergeXml(XmlReader xmlReader, ParseContext context, Action action, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (action == null)
		{
			throw new ArgumentNullException("action");
		}
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_MergeXml_CannotHaveModel), "packageContents");
		}
		ActionParameter actionParameter = null;
		if (xmlReader.Name != null && xmlReader.Name.Equals("ActionParameter") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals("http://schemas.microsoft.com/office/2006/03/BusinessDataCatalog"))
		{
			string text = MetadataObject.ReadXmlName(xmlReader, context);
			foreach (ActionParameter actionParameter2 in action.ActionParameters)
			{
				if (actionParameter2.Name.Equals(text))
				{
					actionParameter = actionParameter2;
					break;
				}
			}
			if (actionParameter == null)
			{
				throw new PackageFormatException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataObject_ModelMismatch), new object[2]
				{
					typeof(ActionParameter).Name,
					text
				}));
			}
			xmlReader.Read();
			actionParameter.ReadXmlLocalizedNames(xmlReader, context, (packageContents & PackageContents.LocalizedNames) == PackageContents.LocalizedNames);
			actionParameter.ReadXmlProperties(xmlReader, context, (packageContents & PackageContents.Properties) == PackageContents.Properties);
			if (xmlReader.Name.Equals("ActionParameter") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		else
		{
			MetadataObject.ResolveMissingElement("ActionParameter", xmlReader, context);
		}
		return actionParameter;
	}

	/// <summary>Reads an <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object from an XML stream. </summary>
	/// <param name="xmlReader">The xmlReader object to be read. </param>
	/// <param name="context">The parse context.</param>
	/// <param name="action">The parent Action object.</param>
	/// <param name="packageContents">One of the PackageContents enumeration values.</param>
	public static ActionParameter ReadXml(XmlReader xmlReader, ParseContext context, Action action, PackageContents packageContents)
	{
		if (xmlReader == null)
		{
			throw new ArgumentNullException("xmlReader");
		}
		if (action == null)
		{
			throw new ArgumentNullException("action");
		}
		if ((packageContents & PackageContents.Model) != PackageContents.Model)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ApplicationRegistry_ReadXml_NeedsModel), "packageContents");
		}
		ActionParameter actionParameter = null;
		if (xmlReader.Name != null && xmlReader.Name.Equals("ActionParameter") && xmlReader.NamespaceURI != null && xmlReader.NamespaceURI.Equals("http://schemas.microsoft.com/office/2006/03/BusinessDataCatalog"))
		{
			string text = MetadataObject.ReadXmlName(xmlReader, context);
			string text2 = MetadataObject.ReadXmlDisplayName(xmlReader, context);
			bool flag = MetadataObject.ReadXmlIsCached(xmlReader, context);
			string attribute = xmlReader.GetAttribute("Index");
			if (attribute == null)
			{
				MetadataObject.ResolveMissingAttribute("Index", xmlReader, context);
			}
			ActionParameterCollection actionParameters = action.ActionParameters;
			if (actionParameters != null)
			{
				bool flag2 = true;
				try
				{
					actionParameter = actionParameters.Create(text, flag, byte.Parse(attribute, NumberFormatInfo.InvariantInfo));
				}
				catch (ArgumentException)
				{
					flag2 = false;
					actionParameter = actionParameters.Create(text, flag, byte.Parse(attribute, NumberFormatInfo.InvariantInfo), resolveName: false);
				}
				actionParameter.DefaultDisplayName = ((text2 != null) ? text2 : text);
				xmlReader.Read();
				actionParameter.ReadXmlLocalizedNames(xmlReader, context, (packageContents & PackageContents.LocalizedNames) == PackageContents.LocalizedNames);
				actionParameter.ReadXmlProperties(xmlReader, context, (packageContents & PackageContents.Properties) == PackageContents.Properties);
				if (!flag2)
				{
					Property property = null;
					foreach (Property property2 in actionParameter.Properties)
					{
						if (property2.Name.Equals("IdOrdinal", StringComparison.Ordinal))
						{
							property = property2;
						}
					}
					if (property == null)
					{
						throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_ActionParameterAdmin_NoField), new object[2] { action.Name, actionParameter.Name }), "name");
					}
					bool flag3 = false;
					if (property.Value != null && property.Value is byte)
					{
						TypeDescriptor identifierTypeDescriptor = GetIdentifierTypeDescriptor(action.Entity, (byte)property.Value);
						if (identifierTypeDescriptor != null)
						{
							flag3 = actionParameter.Name.Equals(ConstructParameterName(identifierTypeDescriptor.Name, (byte)property.Value));
						}
					}
					if (!flag3)
					{
						throw new InvalidMetadataPropertyException("IdOrdinal", actionParameter.Name, typeof(ActionParameter));
					}
				}
			}
			if (xmlReader.Name.Equals("ActionParameter") && xmlReader.NodeType == XmlNodeType.EndElement)
			{
				xmlReader.Read();
			}
		}
		else
		{
			MetadataObject.ResolveMissingElement("ActionParameter", xmlReader, context);
		}
		return actionParameter;
	}

	/// <summary>Writes the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object to the XML stream.</summary>
	/// <param name="xmlWriter">The XMLWriter object to be written </param>
	/// <param name="packageContents">One of the PackageContents enumeration values.</param>
	public override void WriteXml(XmlWriter xmlWriter, PackageContents packageContents)
	{
		if (xmlWriter == null)
		{
			throw new ArgumentNullException("xmlWriter");
		}
		xmlWriter.WriteStartElement("ActionParameter");
		if ((packageContents & PackageContents.Model) == PackageContents.Model)
		{
			xmlWriter.WriteAttributeString("Index", Index.ToString(NumberFormatInfo.InvariantInfo));
		}
		base.WriteXml(xmlWriter, packageContents);
		xmlWriter.WriteEndElement();
	}

	/// <summary>Returns the nearest individually securable ancestor of the <see cref="T:Microsoft.Office.Server.ApplicationRegistry.Administration.ActionParameter" /> object, which happens to be Entity. Of the 14 metadata objects, only ApplicationRegistry, LobSystem, Entity, and Method, have access control lists (ACLs) that can be individually secured. </summary>
	/// <returns>An individually securable metadata object.</returns>
	protected override IndividuallySecurableMetadataObject GetNearestIndividuallySecurableMetadataObjectAncestor()
	{
		return Action.Entity;
	}
}
