import { expect, it, vi } from 'vitest';
import { invokeTool } from './registry.js';
import { httpRequest } from '../utils/http.js';
import { ok } from '../types/result.js';

vi.mock('../utils/http.js', () => ({ httpRequest: vi.fn() }));
vi.mock('../utils/auth-guards.js', () => ({
  requireCsaAuth: () => ok({ auth: { skypeToken: 'test' }, csaToken: 'test' }),
  getApiConfig: () => ({ csaRegion: 'amer', baseUrl: 'https://teams.example' }),
}));

it('lists every team with its group ID and channels', async () => {
  vi.mocked(httpRequest).mockResolvedValueOnce(ok({ status: 200, headers: new Headers(), data: {
    teams: [{
      id: '19:general@thread.skype',
      displayName: 'Engineering',
      description: 'Eng team',
      teamSiteInformation: { groupId: 'group-1' },
      channels: [
        { id: '19:general@thread.skype', displayName: 'General', channelType: 0, isGeneral: true },
        { id: '19:design@thread.skype', displayName: 'Design', channelType: 1, description: 'Reviews' },
      ],
    }],
    chats: [],
  } }));

  expect(await invokeTool('teams_list_teams', {})).toEqual({ success: true, data: {
    count: 1,
    teams: [{
      teamName: 'Engineering',
      teamId: 'group-1',
      description: 'Eng team',
      channels: [
        { channelId: '19:general@thread.skype', channelName: 'General', channelType: 'Standard', description: undefined },
        { channelId: '19:design@thread.skype', channelName: 'Design', channelType: 'Private', description: 'Reviews' },
      ],
    }],
  } });
});
