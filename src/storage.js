// Storage utility — uses localStorage for persistence across sessions
// Drop-in replacement for Claude artifact's window.storage API

const storage = {
  async get(key) {
    try {
      const val = localStorage.getItem(key);
      if (val === null) throw new Error("Not found");
      return { key, value: val };
    } catch (e) {
      throw e;
    }
  },
  async set(key, value) {
    try {
      localStorage.setItem(key, value);
      return { key, value };
    } catch (e) {
      throw e;
    }
  },
  async delete(key) {
    try {
      localStorage.removeItem(key);
      return { key, deleted: true };
    } catch (e) {
      throw e;
    }
  },
  async list(prefix = "") {
    const keys = Object.keys(localStorage).filter(k => k.startsWith(prefix));
    return { keys };
  }
};

export default storage;
