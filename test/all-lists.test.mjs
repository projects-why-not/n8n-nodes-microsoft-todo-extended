import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { describe, it } from 'node:test';

const require = createRequire(import.meta.url);
const { getTasksFromAllLists } = require(
	'../dist/nodes/MicrosoftToDoExtended/GenericFunctions.js',
);

const node = {
	id: 'test-node',
	name: 'Microsoft To Do Extended',
	type: 'n8n-nodes-microsoft-todo-extended.microsoftToDoExtended',
	typeVersion: 1,
	position: [0, 0],
	parameters: {},
};

function createContext(respond) {
	const requests = [];
	return {
		requests,
		context: {
			getCredentials: async () => ({ graphApiBaseUrl: 'https://graph.microsoft.com' }),
			getNode: () => node,
			helpers: {
				httpRequestWithAuthentication: async (_credentialType, options) => {
					requests.push(structuredClone(options));
					return respond(options);
				},
			},
		},
	};
}

describe('Microsoft To Do Extended all-list task retrieval', () => {
	it('gets every page from every list and adds list metadata', async () => {
		const { context, requests } = createContext((options) => {
			if (options.url.endsWith('/v1.0/me/todo/lists')) {
				return {
					value: [
						{ id: 'list-a', displayName: 'Work' },
						{ id: 'list/b', displayName: 'Personal' },
					],
				};
			}
			if (options.url.endsWith('/v1.0/me/todo/lists/list-a/tasks')) {
				return {
					value: [{ id: 'task-a1', title: 'First' }],
					'@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/todo/lists/list-a/tasks?page=2',
				};
			}
			if (options.url.endsWith('/tasks?page=2')) {
				return { value: [{ id: 'task-a2', title: 'Second' }] };
			}
			if (options.url.endsWith('/v1.0/me/todo/lists/list%2Fb/tasks')) {
				return { value: [{ id: 'task-b1', title: 'Third' }] };
			}
			throw new Error(`Unexpected URL: ${options.url}`);
		});

		const tasks = await getTasksFromAllLists.call(context, 0, {
			$filter: "status ne 'completed'",
		});

		assert.deepEqual(tasks, [
			{
				id: 'task-a1',
				title: 'First',
				taskListId: 'list-a',
				taskListName: 'Work',
			},
			{
				id: 'task-a2',
				title: 'Second',
				taskListId: 'list-a',
				taskListName: 'Work',
			},
			{
				id: 'task-b1',
				title: 'Third',
				taskListId: 'list/b',
				taskListName: 'Personal',
			},
		]);
		assert.equal(requests.length, 4);
		assert.deepEqual(requests[1].qs, {
			$filter: "status ne 'completed'",
			$top: 100,
		});
		assert.equal(requests[2].qs, undefined);
		assert.deepEqual(requests[3].qs, {
			$filter: "status ne 'completed'",
			$top: 100,
		});
	});

	it('applies one global limit and stops requesting later lists', async () => {
		const { context, requests } = createContext((options) => {
			if (options.url.endsWith('/v1.0/me/todo/lists')) {
				return {
					value: [
						{ id: 'list-a', displayName: 'Work' },
						{ id: 'list-b', displayName: 'Personal' },
					],
				};
			}
			if (options.url.endsWith('/v1.0/me/todo/lists/list-a/tasks')) {
				return {
					value: [{ id: 'task-1' }, { id: 'task-2' }, { id: 'task-3' }],
				};
			}
			throw new Error(`Later lists should not be requested: ${options.url}`);
		});

		const tasks = await getTasksFromAllLists.call(context, 0, {}, 2);

		assert.deepEqual(
			tasks.map(({ id, taskListId }) => ({ id, taskListId })),
			[
				{ id: 'task-1', taskListId: 'list-a' },
				{ id: 'task-2', taskListId: 'list-a' },
			],
		);
		assert.equal(requests.length, 2);
	});
});
