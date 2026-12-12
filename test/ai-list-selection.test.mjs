import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { describe, it } from 'node:test';

const require = createRequire(import.meta.url);
const { FROM_AI_AUTO_GENERATED_MARKER, Workflow, traverseNodeParameters } = require('n8n-workflow');
const {
	MicrosoftToDoExtended,
} = require('../dist/nodes/MicrosoftToDoExtended/MicrosoftToDoExtended.node.js');

const nodeType = new MicrosoftToDoExtended();
const listExpression = `={{ ${FROM_AI_AUTO_GENERATED_MARKER} $fromAI('List_Name_or_ID') }}`;
const locator = (mode, value) => ({ __rl: true, mode, value });

function createContext(taskListId, lists = [], aiInput = {}, operation = 'create') {
	const node = {
		id: 'test-node',
		name: 'Microsoft To Do Extended',
		type: 'n8n-nodes-microsoft-todo-extended.microsoftToDoExtendedTool',
		typeVersion: 1,
		position: [0, 0],
		parameters: {
			resource: 'task',
			operation,
			taskListId,
			title: 'Send report',
			taskId: 'task-1',
			additionalFields: {},
		},
	};
	const nodeTypes = { getByName: () => nodeType, getByNameAndVersion: () => nodeType };
	const workflow = new Workflow({ nodes: [node], connections: {}, active: false, nodeTypes });
	const inputs = [{ json: aiInput }];
	const requests = [];
	const context = {
		getInputData: () => inputs,
		getNode: () => node,
		getNodeParameter: (key, index, fallback, options) => {
			const parameter = node.parameters[key] ?? fallback;
			return options?.rawExpressions
				? parameter
				: workflow.expression.getParameterValue(
						parameter,
						null,
						0,
						index,
						node.name,
						inputs,
						'manual',
						{},
					);
		},
		getCredentials: async () => ({}),
		continueOnFail: () => false,
		helpers: {
			httpRequestWithAuthentication: async (_credentialType, request) => {
				const url = new URL(request.url);
				requests.push({ method: request.method, path: url.pathname, body: request.body });
				if (url.pathname === '/v1.0/me/todo/lists') {
					return url.search
						? { value: lists }
						: { value: [], '@odata.nextLink': `${url.href}?page=2` };
				}
				return { id: 'task-1' };
			},
			returnJsonArray: (json) => [{ json }],
			constructExecutionMetaData: (data) => data,
		},
	};
	return { node, context, requests };
}

describe('Microsoft To Do Extended list selection for AI agents', () => {
	it('exposes an AI-compatible selector and resolves the model input before creating a task', async () => {
		assert.equal(nodeType.description.usableAsTool, true);
		const selectors = nodeType.description.properties.filter(({ name }) => name === 'taskListId');
		assert.equal(selectors.length, 4);
		assert.ok(
			selectors.every(
				({ type, noDataExpression }) => type === 'resourceLocator' && !noDataExpression,
			),
		);

		const { node, context, requests } = createContext(
			locator('list', listExpression),
			[{ id: 'list/work', displayName: 'Работа' }],
			{ List_Name_or_ID: ' работа ' },
		);
		const args = [];
		traverseNodeParameters(node.parameters, args);
		assert.deepEqual(
			args.map(({ key, type }) => [key, type]),
			[['List_Name_or_ID', 'string']],
		);

		const [[result]] = await nodeType.execute.call(context);
		assert.equal(result.json.id, 'task-1');
		assert.equal(requests.length, 3);
		assert.deepEqual(requests[2], {
			method: 'POST',
			path: '/v1.0/me/todo/lists/list%2Fwork/tasks',
			body: { title: 'Send report' },
		});
	});

	it('accepts a model-supplied exact ID and prefers it over an identical list name', async () => {
		const { context, requests } = createContext(
			locator('id', listExpression),
			[
				{ id: 'different-id', displayName: 'work-id' },
				{ id: 'work-id', displayName: 'Work' },
			],
			{ List_Name_or_ID: 'work-id' },
			'get',
		);
		await nodeType.execute.call(context);
		assert.equal(requests[2].path, '/v1.0/me/todo/lists/work-id/tasks/task-1');
	});

	it('preserves selected and legacy list IDs without an extra lookup', async () => {
		for (const value of ['work-id', locator('list', 'work-id')]) {
			const { context, requests } = createContext(value);
			await nodeType.execute.call(context);
			assert.deepEqual(
				requests.map(({ path }) => path),
				['/v1.0/me/todo/lists/work-id/tasks'],
			);
		}
	});

	it('requires an ID for ambiguous names and never writes to a missing list', async () => {
		const lists = [
			{ id: 'work-a', displayName: 'Work' },
			{ id: 'work-b', displayName: 'WORK' },
		];
		for (const [name, error] of [
			['Work', /Several Microsoft To Do lists/],
			['Unknown', /was not found/],
		]) {
			const { context, requests } = createContext(locator('id', name), lists);
			await assert.rejects(() => nodeType.execute.call(context), error);
			assert.ok(requests.every(({ method }) => method === 'GET'));
		}
	});

	it('loads searchable picker results from all pages', async () => {
		const { context } = createContext('', [
			{ id: 'work-id', displayName: 'Work' },
			{ id: 'personal-id', displayName: 'Personal' },
		]);
		assert.deepEqual(await nodeType.methods.listSearch.searchTaskLists.call(context, 'wo'), {
			results: [{ name: 'Work', value: 'work-id' }],
		});
	});
});
