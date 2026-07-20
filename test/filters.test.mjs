import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { describe, it } from 'node:test';

const require = createRequire(import.meta.url);
const { buildTaskFilter, toGraphDateTime } = require(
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

describe('Microsoft To Do Extended filters', () => {
	it('returns no filter when no options are selected', () => {
		assert.equal(buildTaskFilter({}, node, 0), undefined);
	});

	it('filters out completed tasks', () => {
		assert.equal(buildTaskFilter({ onlyUncompleted: true }, node, 0), "status ne 'completed'");
	});

	it('filters tasks by inclusive due date range', () => {
		assert.equal(
			buildTaskFilter(
				{
					dueAfter: '2026-07-01T00:00:00.000Z',
					dueBefore: '2026-07-31T23:59:59.000Z',
				},
				node,
				0,
			),
			"dueDateTime/dateTime ge '2026-07-01T00:00:00.000Z' and " +
				"dueDateTime/dateTime le '2026-07-31T23:59:59.000Z'",
		);
	});

	it('combines status and date filters', () => {
		assert.equal(
			buildTaskFilter(
				{
					onlyUncompleted: true,
					dueAfter: '2026-07-01T00:00:00.000Z',
				},
				node,
				2,
			),
			"status ne 'completed' and " +
				"dueDateTime/dateTime ge '2026-07-01T00:00:00.000Z'",
		);
	});

	it('rejects an inverted date range', () => {
		assert.throws(
			() =>
				buildTaskFilter(
					{
						dueAfter: '2026-08-01T00:00:00.000Z',
						dueBefore: '2026-07-01T00:00:00.000Z',
					},
					node,
					3,
				),
			/Due After.*before or equal/,
		);
	});

	it('rejects invalid dates', () => {
		assert.throws(() => buildTaskFilter({ dueAfter: 'not-a-date' }, node, 4), /valid date/);
	});

	it('normalizes task date-time values to UTC', () => {
		assert.equal(
			toGraphDateTime('2026-07-01T03:00:00+03:00'),
			'2026-07-01T00:00:00.000Z',
		);
	});
});
