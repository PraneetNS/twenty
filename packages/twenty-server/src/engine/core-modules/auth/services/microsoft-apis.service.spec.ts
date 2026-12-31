import { Test, type TestingModule } from '@nestjs/testing';
import { getRepositoryToken } from '@nestjs/typeorm';

import {
  CalendarChannelSyncStage,
  MessageChannelSyncStage,
} from 'twenty-shared/types';

import { CreateCalendarChannelService } from 'src/engine/core-modules/auth/services/create-calendar-channel.service';
import { CreateConnectedAccountService } from 'src/engine/core-modules/auth/services/create-connected-account.service';
import { CreateMessageChannelService } from 'src/engine/core-modules/auth/services/create-message-channel.service';
import { MicrosoftAPIsService } from 'src/engine/core-modules/auth/services/microsoft-apis.service';
import { UpdateConnectedAccountOnReconnectService } from 'src/engine/core-modules/auth/services/update-connected-account-on-reconnect.service';
import { MessageQueue } from 'src/engine/core-modules/message-queue/message-queue.constants';
import { getQueueToken } from 'src/engine/core-modules/message-queue/utils/get-queue-token.util';
import { type PlaintextString } from 'src/engine/core-modules/secret-encryption/branded-strings/plaintext-string.type';
import { TwentyConfigService } from 'src/engine/core-modules/twenty-config/twenty-config.service';
import { UserWorkspaceEntity } from 'src/engine/core-modules/user-workspace/user-workspace.entity';
import { CalendarChannelEntity } from 'src/engine/metadata-modules/calendar-channel/entities/calendar-channel.entity';
import { ConnectedAccountEntity } from 'src/engine/metadata-modules/connected-account/entities/connected-account.entity';
import { MessageChannelEntity } from 'src/engine/metadata-modules/message-channel/entities/message-channel.entity';
import { ChannelVisibilityRuleSyncSchedulerService } from 'src/engine/permissions/channel-visibility/services/channel-visibility-rule-sync-scheduler.service';
import { WorkspaceOrmManager } from 'src/engine/twenty-orm/workspace-orm.manager';
import { CalendarEventListFetchJob } from 'src/modules/calendar/calendar-event-import-manager/jobs/calendar-event-list-fetch.job';
import { CalendarChannelSyncStatusService } from 'src/modules/calendar/common/services/calendar-channel-sync-status.service';
import { EmailAliasManagerService } from 'src/modules/connected-account/email-alias-manager/services/email-alias-manager.service';
import { AccountsToReconnectService } from 'src/modules/connected-account/services/accounts-to-reconnect.service';
import { MessageChannelSyncStatusService } from 'src/modules/messaging/common/services/message-channel-sync-status.service';
import { SyncMessageFoldersService } from 'src/modules/messaging/message-folder-manager/services/sync-message-folders.service';
import { MessagingMessageListFetchJob } from 'src/modules/messaging/message-import-manager/jobs/messaging-message-list-fetch.job';
import { OnboardingRecentMessagesImportService } from 'src/modules/onboarding-recent-messages-import/services/onboarding-recent-messages-import.service';

describe('MicrosoftAPIsService', () => {
  let service: MicrosoftAPIsService;
  let messageQueueService: { add: jest.Mock };
  let calendarQueueService: { add: jest.Mock };
  let messagingChannelSyncStatusService: {
    resetAndMarkAsMessagesListFetchPending: jest.Mock;
  };
  let calendarChannelSyncStatusService: {
    resetAndMarkAsCalendarEventListFetchPending: jest.Mock;
  };
  let connectedAccountRepository: { findOne: jest.Mock };
  let userWorkspaceRepository: { findOne: jest.Mock };
  let messageChannelRepository: {
    find: jest.Mock;
    findOne: jest.Mock;
    manager: { transaction: jest.Mock };
  };
  let calendarChannelRepository: { find: jest.Mock };

  const workspaceId = 'workspace-id-1';
  const userId = 'user-id-1';
  const userWorkspaceId = 'user-workspace-id-1';
  const workspaceMemberId = 'workspace-member-id-1';
  const connectedAccountId = 'connected-account-id-1';
  const messageChannelId = 'message-channel-id-1';
  const calendarChannelId = 'calendar-channel-id-1';

  beforeEach(async () => {
    messageQueueService = { add: jest.fn().mockResolvedValue(undefined) };
    calendarQueueService = { add: jest.fn().mockResolvedValue(undefined) };
    messagingChannelSyncStatusService = {
      resetAndMarkAsMessagesListFetchPending: jest
        .fn()
        .mockResolvedValue(undefined),
    };
    calendarChannelSyncStatusService = {
      resetAndMarkAsCalendarEventListFetchPending: jest
        .fn()
        .mockResolvedValue(undefined),
    };
    connectedAccountRepository = {
      findOne: jest.fn().mockResolvedValue({
        id: connectedAccountId,
        archivedAt: null,
      }),
    };
    userWorkspaceRepository = {
      findOne: jest.fn().mockResolvedValue({ id: userWorkspaceId }),
    };
    messageChannelRepository = {
      find: jest.fn(),
      findOne: jest.fn(),
      manager: {
        transaction: jest.fn(async (cb) =>
          cb({
            getRepository: jest.fn(() => ({
              update: jest.fn().mockResolvedValue(undefined),
            })),
          }),
        ),
      },
    };
    calendarChannelRepository = {
      find: jest.fn(),
    };

    const module: TestingModule = await Test.createTestingModule({
      providers: [
        MicrosoftAPIsService,
        {
          provide: ChannelVisibilityRuleSyncSchedulerService,
          useValue: { scheduleSync: jest.fn().mockResolvedValue(undefined) },
        },
        {
          provide: WorkspaceOrmManager,
          useValue: {
            executeInWorkspaceContext: jest.fn((cb) => cb()),
          },
        },
        {
          provide: getQueueToken(MessageQueue.messagingQueue),
          useValue: messageQueueService,
        },
        {
          provide: getQueueToken(MessageQueue.calendarQueue),
          useValue: calendarQueueService,
        },
        {
          provide: getQueueToken(MessageQueue.webhookQueue),
          useValue: { add: jest.fn().mockResolvedValue(undefined) },
        },
        {
          provide: AccountsToReconnectService,
          useValue: {
            removeAccountToReconnect: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: MessageChannelSyncStatusService,
          useValue: messagingChannelSyncStatusService,
        },
        {
          provide: CalendarChannelSyncStatusService,
          useValue: calendarChannelSyncStatusService,
        },
        {
          provide: CreateMessageChannelService,
          useValue: {
            createMessageChannel: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: CreateCalendarChannelService,
          useValue: {
            createCalendarChannel: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: CreateConnectedAccountService,
          useValue: {
            createConnectedAccount: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: UpdateConnectedAccountOnReconnectService,
          useValue: {
            updateConnectedAccountOnReconnect: jest
              .fn()
              .mockResolvedValue(undefined),
          },
        },
        {
          provide: TwentyConfigService,
          useValue: {
            get: jest.fn((key: string) => {
              if (
                key === 'MESSAGING_PROVIDER_MICROSOFT_ENABLED' ||
                key === 'CALENDAR_PROVIDER_MICROSOFT_ENABLED'
              ) {
                return true;
              }

              return false;
            }),
          },
        },
        {
          provide: SyncMessageFoldersService,
          useValue: {
            syncMessageFolders: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: EmailAliasManagerService,
          useValue: {
            refreshHandleAliases: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: OnboardingRecentMessagesImportService,
          useValue: {
            importRecentMessages: jest.fn().mockResolvedValue(undefined),
          },
        },
        {
          provide: getRepositoryToken(ConnectedAccountEntity),
          useValue: connectedAccountRepository,
        },
        {
          provide: getRepositoryToken(UserWorkspaceEntity),
          useValue: userWorkspaceRepository,
        },
        {
          provide: getRepositoryToken(MessageChannelEntity),
          useValue: messageChannelRepository,
        },
        {
          provide: getRepositoryToken(CalendarChannelEntity),
          useValue: calendarChannelRepository,
        },
      ],
    }).compile();

    service = module.get<MicrosoftAPIsService>(MicrosoftAPIsService);
  });

  describe('refreshMicrosoftRefreshToken', () => {
    it('should reset failed message and calendar channels using channel ids before enqueuing sync jobs', async () => {
      messageChannelRepository.find.mockResolvedValue([
        {
          id: messageChannelId,
          syncStage: MessageChannelSyncStage.FAILED,
          isSyncEnabled: true,
        },
      ]);
      calendarChannelRepository.find.mockResolvedValue([
        {
          id: calendarChannelId,
          syncStage: CalendarChannelSyncStage.FAILED,
          isSyncEnabled: true,
        },
      ]);

      await service.refreshMicrosoftRefreshToken({
        handle: 'user@example.com',
        userId,
        workspaceMemberId,
        workspaceId,
        accessToken: 'new-access-token' as PlaintextString,
        refreshToken: 'new-refresh-token' as PlaintextString,
        calendarVisibility: undefined,
        messageVisibility: undefined,
      });

      expect(
        messagingChannelSyncStatusService.resetAndMarkAsMessagesListFetchPending,
      ).toHaveBeenCalledTimes(1);
      expect(
        messagingChannelSyncStatusService.resetAndMarkAsMessagesListFetchPending,
      ).toHaveBeenCalledWith([messageChannelId], workspaceId);
      expect(
        messagingChannelSyncStatusService.resetAndMarkAsMessagesListFetchPending,
      ).not.toHaveBeenCalledWith([connectedAccountId], workspaceId);

      expect(
        calendarChannelSyncStatusService.resetAndMarkAsCalendarEventListFetchPending,
      ).toHaveBeenCalledTimes(1);
      expect(
        calendarChannelSyncStatusService.resetAndMarkAsCalendarEventListFetchPending,
      ).toHaveBeenCalledWith([calendarChannelId], workspaceId);
      expect(
        calendarChannelSyncStatusService.resetAndMarkAsCalendarEventListFetchPending,
      ).not.toHaveBeenCalledWith([connectedAccountId], workspaceId);

      expect(
        messagingChannelSyncStatusService.resetAndMarkAsMessagesListFetchPending
          .mock.invocationCallOrder[0],
      ).toBeLessThan(messageQueueService.add.mock.invocationCallOrder[0]);
      expect(
        calendarChannelSyncStatusService
          .resetAndMarkAsCalendarEventListFetchPending.mock
          .invocationCallOrder[0],
      ).toBeLessThan(calendarQueueService.add.mock.invocationCallOrder[0]);

      expect(messageQueueService.add).toHaveBeenCalledWith(
        MessagingMessageListFetchJob.name,
        { workspaceId, messageChannelId },
        { workspaceId, isWorkspaceJob: true },
      );
      expect(calendarQueueService.add).toHaveBeenCalledWith(
        CalendarEventListFetchJob.name,
        { calendarChannelId, workspaceId },
        { workspaceId, isWorkspaceJob: true },
      );
    });

    it('should not reset or enqueue channels that are still pending configuration', async () => {
      messageChannelRepository.find.mockResolvedValue([
        {
          id: messageChannelId,
          syncStage: MessageChannelSyncStage.PENDING_CONFIGURATION,
          isSyncEnabled: true,
        },
      ]);
      calendarChannelRepository.find.mockResolvedValue([
        {
          id: calendarChannelId,
          syncStage: CalendarChannelSyncStage.PENDING_CONFIGURATION,
          isSyncEnabled: true,
        },
      ]);

      await service.refreshMicrosoftRefreshToken({
        handle: 'user@example.com',
        userId,
        workspaceMemberId,
        workspaceId,
        accessToken: 'new-access-token' as PlaintextString,
        refreshToken: 'new-refresh-token' as PlaintextString,
        calendarVisibility: undefined,
        messageVisibility: undefined,
      });

      expect(
        messagingChannelSyncStatusService.resetAndMarkAsMessagesListFetchPending,
      ).not.toHaveBeenCalled();
      expect(
        calendarChannelSyncStatusService.resetAndMarkAsCalendarEventListFetchPending,
      ).not.toHaveBeenCalled();
      expect(messageQueueService.add).not.toHaveBeenCalled();
      expect(calendarQueueService.add).not.toHaveBeenCalled();
    });
  });
});
