import type { ICredentialType, INodeProperties, Icon } from 'n8n-workflow';

export class MicrosoftToDoExtendedOAuth2Api implements ICredentialType {
	name = 'microsoftToDoExtendedOAuth2Api';

	extends = ['oAuth2Api'];

	displayName = 'Microsoft To Do Extended OAuth2 API';

	icon: Icon = {
		light: 'file:../nodes/MicrosoftToDoExtended/microsoftToDoExtended.svg',
		dark: 'file:../nodes/MicrosoftToDoExtended/microsoftToDoExtended.dark.svg',
	};

	documentationUrl = 'https://learn.microsoft.com/en-us/graph/auth-v2-user';

	properties: INodeProperties[] = [
		{
			displayName: 'Grant Type',
			name: 'grantType',
			type: 'hidden',
			default: 'authorizationCode',
		},
		{
			displayName: 'Authorization URL',
			name: 'authUrl',
			type: 'string',
			default: 'https://login.microsoftonline.com/common/oauth2/v2.0/authorize',
		},
		{
			displayName: 'Access Token URL',
			name: 'accessTokenUrl',
			type: 'string',
			default: 'https://login.microsoftonline.com/common/oauth2/v2.0/token',
		},
		{
			displayName: 'Scope',
			name: 'scope',
			type: 'hidden',
			default: 'openid offline_access Tasks.ReadWrite',
		},
		{
			displayName: 'Auth URI Query Parameters',
			name: 'authQueryParameters',
			type: 'hidden',
			default: 'response_mode=query&prompt=select_account',
		},
		{
			displayName: 'Authentication',
			name: 'authentication',
			type: 'hidden',
			default: 'body',
		},
		{
			displayName: 'Microsoft Graph API Base URL',
			name: 'graphApiBaseUrl',
			type: 'options',
			options: [
				{
					name: 'Global',
					value: 'https://graph.microsoft.com',
				},
				{
					name: 'US Government',
					value: 'https://graph.microsoft.us',
				},
				{
					name: 'US Government DOD',
					value: 'https://dod-graph.microsoft.us',
				},
			],
			default: 'https://graph.microsoft.com',
		},
	];
}
