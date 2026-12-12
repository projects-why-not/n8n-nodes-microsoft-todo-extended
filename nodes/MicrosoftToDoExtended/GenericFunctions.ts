import type {
	IDataObject,
	IExecuteFunctions,
	IHttpRequestOptions,
	IHttpRequestMethods,
	ILoadOptionsFunctions,
	JsonObject,
} from 'n8n-workflow';
import { isResourceLocatorValue, NodeApiError, NodeOperationError } from 'n8n-workflow';

const CREDENTIAL_TYPE = 'microsoftToDoExtendedOAuth2Api';
const DEFAULT_GRAPH_API_BASE_URL = 'https://graph.microsoft.com';

export function toGraphDateTime(value: string | number): string {
	const date = new Date(value);
	if (Number.isNaN(date.getTime())) {
		throw new Error('Invalid date and time');
	}
	return date.toISOString();
}

export function buildTaskFilter(
	filters: IDataObject,
	node: ReturnType<IExecuteFunctions['getNode']>,
	itemIndex: number,
): string | undefined {
	const expressions: string[] = [];

	if (filters.onlyUncompleted === true) {
		expressions.push("status ne 'completed'");
	}

	const dueAfter = typeof filters.dueAfter === 'string' ? filters.dueAfter : undefined;
	const dueBefore = typeof filters.dueBefore === 'string' ? filters.dueBefore : undefined;
	const dueAfterDate = dueAfter ? new Date(dueAfter) : undefined;
	const dueBeforeDate = dueBefore ? new Date(dueBefore) : undefined;

	if (dueAfterDate && Number.isNaN(dueAfterDate.getTime())) {
		throw new NodeOperationError(node, 'The "Due After" value is not a valid date', {
			itemIndex,
		});
	}
	if (dueBeforeDate && Number.isNaN(dueBeforeDate.getTime())) {
		throw new NodeOperationError(node, 'The "Due Before" value is not a valid date', {
			itemIndex,
		});
	}
	if (dueAfterDate && dueBeforeDate && dueAfterDate > dueBeforeDate) {
		throw new NodeOperationError(
			node,
			'The "Due After" date must be before or equal to the "Due Before" date',
			{ itemIndex },
		);
	}

	if (dueAfterDate) {
		expressions.push(`dueDateTime/dateTime ge '${dueAfterDate.toISOString()}'`);
	}
	if (dueBeforeDate) {
		expressions.push(`dueDateTime/dateTime le '${dueBeforeDate.toISOString()}'`);
	}

	return expressions.length > 0 ? expressions.join(' and ') : undefined;
}

export async function microsoftApiRequest(
	this: IExecuteFunctions | ILoadOptionsFunctions,
	method: IHttpRequestMethods,
	resource: string,
	itemIndex: number,
	body: IDataObject = {},
	qs: IDataObject = {},
	uri?: string,
) {
	const credentials = await this.getCredentials(CREDENTIAL_TYPE);
	const baseUrl = (
		typeof credentials.graphApiBaseUrl === 'string' && credentials.graphApiBaseUrl !== ''
			? credentials.graphApiBaseUrl
			: DEFAULT_GRAPH_API_BASE_URL
	).replace(/\/+$/, '');

	const options: IHttpRequestOptions = {
		headers: {
			'Content-Type': 'application/json',
		},
		method,
		body,
		qs,
		url: uri ?? `${baseUrl}/v1.0/me${resource}`,
		json: true,
	};

	if (Object.keys(qs).length === 0) {
		delete options.qs;
	}
	if (Object.keys(body).length === 0) {
		delete options.body;
	}

	try {
		return await this.helpers.httpRequestWithAuthentication.call(
			this,
			CREDENTIAL_TYPE,
			options,
		);
	} catch (error) {
		throw new NodeApiError(this.getNode(), error as JsonObject, { itemIndex });
	}
}

export async function microsoftApiRequestAllItems(
	this: IExecuteFunctions | ILoadOptionsFunctions,
	propertyName: string,
	method: IHttpRequestMethods,
	endpoint: string,
	itemIndex: number,
	body: IDataObject = {},
	query: IDataObject = {},
) {
	const returnData: IDataObject[] = [];
	let responseData: IDataObject;
	let uri: string | undefined;

	query.$top = 100;

	do {
		responseData = (await microsoftApiRequest.call(
			this,
			method,
			endpoint,
			itemIndex,
			body,
			uri ? {} : query,
			uri,
		)) as IDataObject;
		uri =
			typeof responseData['@odata.nextLink'] === 'string'
				? responseData['@odata.nextLink']
				: undefined;
		returnData.push(...((responseData[propertyName] as IDataObject[] | undefined) ?? []));
	} while (uri !== undefined);

	return returnData;
}

// Keep support for list IDs saved as strings by earlier versions of the node.
export async function getTaskListPath(this: IExecuteFunctions, itemIndex: number): Promise<string> {
	const parameter = this.getNodeParameter('taskListId', itemIndex, '');
	const locator = isResourceLocatorValue(parameter) ? parameter : undefined;
	const selection = locator ? locator.value : parameter;
	if (typeof selection !== 'string' || !selection.trim()) {
		throw new NodeOperationError(
			this.getNode(),
			'Choose a Microsoft To Do list or provide its name or ID',
			{
				itemIndex,
			},
		);
	}

	if (!locator) return `/todo/lists/${encodeURIComponent(selection)}`;

	const raw = this.getNodeParameter('taskListId', itemIndex, '', { rawExpressions: true });
	if (locator.mode === 'list' && isResourceLocatorValue(raw) && raw.value === selection) {
		return `/todo/lists/${encodeURIComponent(selection)}`;
	}

	const nameOrId = selection.trim();
	const lists = await microsoftApiRequestAllItems.call(
		this,
		'value',
		'GET',
		'/todo/lists',
		itemIndex,
	);
	const byId = lists.find(({ id }) => id === nameOrId);
	if (byId) return `/todo/lists/${encodeURIComponent(nameOrId)}`;

	const matches = lists.filter(
		({ id, displayName }) =>
			typeof id === 'string' &&
			id !== '' &&
			typeof displayName === 'string' &&
			displayName.toLowerCase() === nameOrId.toLowerCase(),
	);
	if (matches.length !== 1) {
		const message = matches.length
			? `Several Microsoft To Do lists are named "${nameOrId}". Provide the list ID.`
			: `Microsoft To Do list "${nameOrId}" was not found. Provide an existing list name or ID.`;
		throw new NodeOperationError(this.getNode(), message, { itemIndex });
	}

	return `/todo/lists/${encodeURIComponent(matches[0].id as string)}`;
}

export async function getTasksFromAllLists(
	this: IExecuteFunctions,
	itemIndex: number,
	query: IDataObject = {},
	limit?: number,
): Promise<IDataObject[]> {
	const lists = await microsoftApiRequestAllItems.call(
		this,
		'value',
		'GET',
		'/todo/lists',
		itemIndex,
	);
	const tasks: IDataObject[] = [];

	for (const list of lists) {
		if (typeof list.id !== 'string' || list.id === '') {
			continue;
		}

		const listTasks = await microsoftApiRequestAllItems.call(
			this,
			'value',
			'GET',
			`/todo/lists/${encodeURIComponent(list.id)}/tasks`,
			itemIndex,
			undefined,
			{ ...query },
		);

		for (const task of listTasks) {
			tasks.push({
				...task,
				taskListId: list.id,
				taskListName: typeof list.displayName === 'string' ? list.displayName : '',
			});
		}

		if (limit !== undefined && tasks.length >= limit) {
			return tasks.slice(0, limit);
		}
	}

	return tasks;
}
