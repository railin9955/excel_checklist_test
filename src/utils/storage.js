import localforage from 'localforage';

localforage.config({
  name: 'Excel2Task',
  storeName: 'workspace'
});

export const saveWorkspace = async (fileBuffer, tasks, fileName, statuses = {}) => {
  try {
    await localforage.setItem('originalFileBuffer', fileBuffer);
    await localforage.setItem('tasksData', tasks);
    await localforage.setItem('originalFileName', fileName);
    await localforage.setItem('statusData', statuses);
  } catch (error) {
    console.error('자동 저장 실패:', error);
  }
};

export const loadWorkspace = async () => {
  try {
    const fileBuffer = await localforage.getItem('originalFileBuffer');
    const tasks = await localforage.getItem('tasksData');
    const fileName = await localforage.getItem('originalFileName');
    const statuses = (await localforage.getItem('statusData')) || {};
    if (fileBuffer && tasks) return { fileBuffer, tasks, fileName, statuses };
    return null;
  } catch (error) {
    console.error('데이터 복구 실패:', error);
    return null;
  }
};

export const clearWorkspace = async () => {
  await localforage.clear();
};
