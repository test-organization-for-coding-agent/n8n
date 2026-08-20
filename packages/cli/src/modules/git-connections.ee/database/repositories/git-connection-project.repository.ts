import { Service } from '@n8n/di';
import { DataSource, In, Not, Repository } from '@n8n/typeorm';

import { GitConnectionProject } from '../entities/git-connection-project.entity';

@Service()
export class GitConnectionProjectRepository extends Repository<GitConnectionProject> {
	constructor(dataSource: DataSource) {
		super(GitConnectionProject, dataSource.manager);
	}

	async findProjectIdsByConnection(gitConnectionId: string) {
		const rows = await this.find({
			where: { gitConnectionId },
			select: { projectId: true },
			order: { projectId: 'ASC' },
		});
		return rows.map(({ projectId }) => projectId);
	}

	/**
	 * Reconciles the connection's project links to exactly `projectIds`: links new
	 * or moved projects (the `projectId` primary key enforces one connection per
	 * project) and prunes links for projects no longer in the working copy, so a
	 * later push doesn't resurrect a project that was deleted upstream. The prune
	 * and the upsert run in one transaction to keep the link set consistent.
	 *
	 * An empty list is a deliberate no-op rather than "unlink everything": pull
	 * only reaches here with an existing working copy, so no imported projects
	 * means a non-project or malformed export, not an instruction to wipe links.
	 */
	async syncConnectionProjects(gitConnectionId: string, projectIds: string[]) {
		if (projectIds.length === 0) return;
		await this.manager.transaction(async (trx) => {
			await trx.delete(GitConnectionProject, {
				gitConnectionId,
				projectId: Not(In(projectIds)),
			});
			await trx.upsert(
				GitConnectionProject,
				projectIds.map((projectId) => ({ projectId, gitConnectionId })),
				['projectId'],
			);
		});
	}
}
