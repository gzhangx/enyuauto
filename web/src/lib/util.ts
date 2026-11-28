
import type { ProjectTaskParams, CreateTaskResponse, FreedCampOps, FreedCampProcessor, ICurrentSessionData, FreedCampLoginParams, LoginResponse, IProjectTasksResult } from '../../shared/freedcampTypes';
import { freedcampApi } from './api';

export const DoGoogleSignIn = false;


async function login({ username, password }: FreedCampLoginParams): Promise<LoginResponse> {    
    const res = await freedcampApi({
        subAction: 'login',
            username: username || '',
            password: password || '',
    });

    return res as unknown as LoginResponse;
}

function getProcessor(loginToken: LoginResponse): FreedCampProcessor {
    // Initialize session by logging in

    async function doPostAttachment(taskId: string, params: ProjectTaskParams): Promise<any> {
        const res = await freedcampApi({
            subAction: 'doPostAttachment',            
                cookies: loginToken.Cookie,
                taskId,
                description: params.description,
                assignedToId: params.assigned_to_id,
                dueDate: params.due_ts,
                due_date: params.due_date,
                start_date: params.start_date,
                title: params.title,
                status: params.status,
                status_id: params.status_id,
        });
        return res;
    }

    async function createTask(projectAndGroup: ProjectTaskParams, title: string, start_date: string, due_date:string): Promise<CreateTaskResponse> {
        const res = await freedcampApi<CreateTaskResponse>({
            subAction: 'createTask',
                cookies: loginToken.Cookie,
                projectId: projectAndGroup.project_id,
                title,
            description: projectAndGroup.description,
                dueDate : undefined,
                due_date: due_date,
                start_date: start_date,
                assignedToId: undefined,
                parentId: projectAndGroup.h_parent_id,
        });
        return res;
    }

    async function deleteTask(taskId: string | number): Promise<any> {
        const res = await freedcampApi({
            subAction: 'deleteTask',
            cookies: loginToken.Cookie,
            taskId: String(taskId),
        });
        return res;
    }

    async function getSessionCurrentData(): Promise<ICurrentSessionData> {
        const res = await freedcampApi({            
            subAction: 'getSessionCurrentData',            
            cookies: loginToken.Cookie,
            
        });
        return res as ICurrentSessionData;
    }

    async function getTasksForProjects(projectId: string, pageNumber: number = 1): Promise<IProjectTasksResult> {
        const res = await freedcampApi({
            subAction: 'getTasksForProjects',
            cookies: loginToken.Cookie,
            projectId,
            pageNumber,
        });
        return res.data as IProjectTasksResult;
    }

    async function getTask(taskId: string | number) {
        const res = await freedcampApi({
            subAction: 'getTask',
            cookies: loginToken.Cookie,
            taskId: String(taskId),
        });
        const payload = (res as { data?: { tasks?: ProjectTaskParams[]; task?: ProjectTaskParams } })?.data ?? res;
        const task = Array.isArray((payload as { tasks?: ProjectTaskParams[] })?.tasks)
            ? (payload as { tasks: ProjectTaskParams[] }).tasks[0]
            : ((payload as { task?: ProjectTaskParams }).task || payload);
        return (task || {}) as ProjectTaskParams;
    }

    async function addComment(taskId: string | number, description: string): Promise<any> {
        return await freedcampApi({
            subAction: 'addComment',
            cookies: loginToken.Cookie,
            taskId: String(taskId),
            description,
        });
    }

    async function likeComment(commentId: string | number, liked: boolean, description?: string, taskId?: string | number): Promise<any> {
        return await freedcampApi({
            subAction: 'likeComment',
            cookies: loginToken.Cookie,
            commentId: String(commentId),
            taskId: taskId ? String(taskId) : undefined,
            liked: liked ? '1' : '0',
            description,
        });
    }

    async function getUnreadCommentTaskIds(): Promise<string[]> {
        const res = await freedcampApi<{ taskIds?: string[] }>({
            subAction: 'getUnreadCommentTaskIds',
            cookies: loginToken.Cookie,
        });
        return Array.isArray(res?.taskIds) ? res.taskIds.map(String) : [];
    }

    return {
        doPostAttachment,
        createTask,
        deleteTask,
        getSessionCurrentData,
        getTasksForProjects,
        getTask,
        addComment,
        likeComment,
        getUnreadCommentTaskIds,
    };
}

export const freedCampOps: FreedCampOps = {
    login,
    getProcessor,
};

