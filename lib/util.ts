import * as gs from '@gzhangx/googleapi';

import type { FreedCampLoginParams, LoginResponse, ProjectTaskParams, CreateTaskResponse, FreedCampProcessor, ICurrentSessionData, FreedCampOps, IProjectTasksResult} from '../web/shared/freedcampTypes';


async function login({ username, password }: FreedCampLoginParams): Promise<LoginResponse> {
    const auth = {
        is_ajax1: true,
        time_on_page1: 5,
        assets_version1: 1866,
        username,
        password,
        remember: 1,
        f_ajax_login: 1,
    };

    const formData = gs.util.getFormData(auth);
    const res = await gs.util.doHttpRequest({
        method: 'POST',
        url: 'https://freedcamp.com/login',
        data: formData || '',
        headers: {
            'Content-Type': 'application/x-www-form-urlencoded',
        },
    });

    const rsp = res as {
        headers: {
            'set-cookie': string[];
        };
    };
    return { Cookie: rsp.headers['set-cookie'].join('; ') };
}

function getProcessor(loginResponse: LoginResponse): FreedCampProcessor {
    //const loginRes = await login({});
    //const cookies = loginRes.headers['set-cookie'];

    async function doPostMultiPart(path: string, json: string | object): Promise<any> {
        if (typeof json !== 'string') {
            json = JSON.stringify(json);
        }
        const data = `------geckoformboundarya5436b018dcf600688cc0244d5319984\r\nContent-Disposition: form-data; name="data"\r\n
${json}${
            '\r\n'
            }------geckoformboundarya5436b018dcf600688cc0244d5319984--\r\n`;
        console.log('DEBUGsubmit data', {
            method: 'POST',
            url: `https://freedcamp.com${path}`,
            data,
            headers: {
                Cookie: loginResponse.Cookie,                
                'Content-Type': 'multipart/form-data; boundary=----geckoformboundarya5436b018dcf600688cc0244d5319984',
            },
        })
        const res = await gs.util.doHttpRequest({
            method: 'POST',
            url: `https://freedcamp.com${path}`,
            data,
            headers: {
                Cookie: loginResponse.Cookie,                
                'Content-Type': 'multipart/form-data; boundary=----geckoformboundarya5436b018dcf600688cc0244d5319984',
            },
        });
        const resData = res.data as any;
        console.log('DEBUGsubmit resdata ', resData?.http_code,resData?.msg,resData?.data)
        return res;
    }

    async function doPostAttachment(taskId: string, params: ProjectTaskParams): Promise<any> {
        return await doPostMultiPart(`/iapi/tasks/${taskId}`, { 
            ...params,
            "conditions": { "filter": {}, "order": {}, "substring": "", "f_use_and": "0" }, 
            "time_on_page": 37378 
        });
    }

    async function createTask(projectAndGroup: ProjectTaskParams, title: string, start_date: string ,due_date: string): Promise<CreateTaskResponse> {
        const res = await doPostMultiPart('/iapi/tasks',
            {
                "title": title,
                "assigned_to_id": "0", 
                ...projectAndGroup, 
                start_date,
                due_date,
                "conditions": {"filter": {}, "order": {}, "substring": "", "f_use_and": "0"},
                "time_on_page": 3704
            }
        );
        const result = res.data;
        console.log('DEBUGsubmit create task resdata ', res.data?.http_code,res.data?.msg,res.data?.data)
        return {
            result,
            id: result.data.tasks[0].id,
        };
    }

    async function doDelAction(path: string): Promise<any> {
        const res = await gs.util.doHttpRequest({
            method: 'DELETE',
            url: `https://freedcamp.com${path}`,
            headers: {
                Cookie: loginResponse.Cookie,
            },
        });
        return res.data;
    }

    async function doGetAction(path: string): Promise<any> {
        const res = await gs.util.doHttpRequest({
            method: 'GET',
            url: `https://freedcamp.com${path}`,
            headers: {
                Cookie: loginResponse.Cookie,
            },
        });
        return res.data;
    };

    async function deleteTask(taskId: string | number): Promise<any> {
        const res = await doDelAction(`/iapi/tasks/${taskId}`);
        return res;
    }

    async function getSessionCurrentData(): Promise<ICurrentSessionData> {
        const res = await doGetAction('/iapi/sessions/current');
        return res as ICurrentSessionData;
    }

    async function getTasksForProjects(projectId: string, pageNumber: number = 1): Promise<IProjectTasksResult> {
        const res = await doGetAction(`/iapi/tasks?project_id=${
            projectId
        }&page_num=${pageNumber}&filter={}&order={}&substring=""&f_use_and=0&f_react_app=1&f_include_tr_data=1&f_include_tags=0&f_include_ms_data=true&group_mode=lists&group_mode_tpl_id=`);
        return res as IProjectTasksResult;
    }

    async function getTask(taskId: string | number): Promise<ProjectTaskParams> {
        const res = await doGetAction(`/iapi/tasks/${taskId}?f_react_app=1`);
        const payload = res?.data ?? res;
        const task = Array.isArray(payload?.tasks) ? payload.tasks[0] : (payload?.task || payload);
        return (task || {}) as ProjectTaskParams;
    }

    async function addComment(taskId: string | number, description: string): Promise<any> {
        const res = await doPostMultiPart('/iapi/comments', {
            item_id: String(taskId),
            app_id: '2',
            description,
        });
        const payload = res?.data ?? res;
        const code = Number(payload?.http_code);
        if (code && code >= 400) {
            throw new Error(payload?.msg || 'FreedCamp did not accept the comment');
        }
        return payload;
    }

    async function likeComment(commentId: string | number, liked: boolean, _description?: string, _taskId?: string | number): Promise<any> {
        // FreedCamp web app: POST likes a comment, DELETE removes it.
        // Path is /iapi/likes/{appId}/{commentId}; 602 is the comment-like app id.
        const path = `/iapi/likes/602/${encodeURIComponent(String(commentId))}`;
        const headers = {
            Cookie: loginResponse.Cookie,
            Accept: 'application/json',
            'X-Requested-With': 'XMLHttpRequest',
        };
        const res = await gs.util.doHttpRequest({
            method: liked ? 'POST' : 'DELETE',
            url: `https://freedcamp.com${path}`,
            headers,
        });
        const body = (res?.data && typeof res.data === 'object' ? res.data : res) as {
            http_code?: number;
            msg?: string;
            data?: { likes?: unknown };
        };
        const code = Number(body?.http_code);
        if (code && code >= 400) {
            throw new Error(body?.msg || 'FreedCamp did not accept the like');
        }
        const likes = body?.data?.likes;
        return {
            http_code: code || 200,
            msg: body?.msg,
            data: body?.data,
            comment: {
                id: String(commentId),
                f_liked: liked,
                ...(Array.isArray(likes) ? { likes_count: likes.length } : {}),
            },
        };
    }

    async function getUnreadCommentTaskIds(): Promise<string[]> {
        const res = await doGetAction('/iapi/notifications?limit=200&offset=0&f_react_app=1');
        const payload = res?.data ?? res;
        const list = payload?.notifications || payload?.data?.notifications || [];
        if (!Array.isArray(list)) return [];
        const ids = new Set<string>();
        for (const note of list) {
            if (String(note?.app_id) !== '2' || !note?.item_id) continue;
            const actions = Array.isArray(note.actions) ? note.actions : [];
            const isComment = actions.some((action: { action_type?: number }) => Number(action?.action_type) === 9);
            if (isComment) ids.add(String(note.item_id));
        }
        return [...ids];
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
}
