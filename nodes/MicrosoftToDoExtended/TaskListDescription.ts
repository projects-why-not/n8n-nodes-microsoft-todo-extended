import type { INodeProperties } from 'n8n-workflow';

export const taskListSelector: INodeProperties = {
	displayName: 'List Name or ID',
	name: 'taskListId',
	type: 'resourceLocator',
	default: { mode: 'list', value: '' },
	required: true,
	description: 'Select a Microsoft To Do list or provide its exact name or ID',
	modes: [
		{
			displayName: 'From List',
			name: 'list',
			type: 'list',
			typeOptions: {
				searchListMethod: 'searchTaskLists',
				searchable: true,
			},
		},
		{
			displayName: 'By Name or ID',
			name: 'id',
			type: 'string',
			placeholder: 'Work',
		},
	],
};
