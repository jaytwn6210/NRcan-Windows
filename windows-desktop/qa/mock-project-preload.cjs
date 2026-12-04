const saved = new Map();
window.desktopProjects = {
  async list() {
    return [...saved.values()].map(project => ({ id: project.id, name: project.name, updatedAt: project.updatedAt })).sort((a, b) => b.updatedAt.localeCompare(a.updatedAt));
  },
  async load(id) { return saved.has(id) ? structuredClone(saved.get(id)) : null; },
  async save(input) {
    const project = structuredClone(input);
    project.updatedAt = new Date().toISOString();
    saved.set(project.id, project);
    return { id: project.id, updatedAt: project.updatedAt };
  }
};
