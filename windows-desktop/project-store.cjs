const path = require('path');
const fs = require('fs/promises');
const projectCore = require('./project-core.js');

function createProjectStore(directory) {
  const fileFor = id => {
    if (!/^[a-z0-9-]{8,80}$/i.test(String(id || ''))) throw Error('專案 ID 不正確。');
    return path.join(directory, `${id}.json`);
  };
  return {
    async list() {
      let names;
      try { names = await fs.readdir(directory); }
      catch (error) { if (error.code === 'ENOENT') return []; throw error; }
      const projects = [];
      for (const name of names.filter(value => /^[a-z0-9-]{8,80}\.json$/i.test(value))) {
        try {
          const project = projectCore.normalize(JSON.parse(await fs.readFile(path.join(directory, name), 'utf8')));
          projects.push({ id: project.id, name: project.name, updatedAt: project.updatedAt });
        } catch (error) { console.error('PROJECT LIST ERROR:', name, error.message); }
      }
      return projects.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
    },
    async load(id) {
      try { return projectCore.normalize(JSON.parse(await fs.readFile(fileFor(id), 'utf8'))); }
      catch (error) { if (error.code === 'ENOENT') return null; throw error; }
    },
    async save(input) {
      const supplied = JSON.stringify(input);
      if (!supplied || supplied.length > 128 * 1024) throw Error('專案資料超出允許大小。');
      const project = projectCore.normalize(input);
      project.updatedAt = new Date().toISOString();
      const file = fileFor(project.id);
      const temporary = `${file}.tmp-${process.pid}-${Math.random().toString(36).slice(2)}`;
      await fs.mkdir(directory, { recursive: true });
      try {
        await fs.writeFile(temporary, JSON.stringify(project, null, 2), { encoding: 'utf8', flag: 'wx' });
        await fs.rename(temporary, file);
      } finally {
        await fs.unlink(temporary).catch(error => { if (error.code !== 'ENOENT') console.error('PROJECT TEMP CLEANUP:', error); });
      }
      return { id: project.id, updatedAt: project.updatedAt };
    }
  };
}

module.exports = { createProjectStore };
