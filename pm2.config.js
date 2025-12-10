module.exports = {
  apps: [
    {
      name: "docx2html",
      script: "./src/docx-to-html-node.js",
      args: "serve --port 3000",
      instances: 1,
      autorestart: true,
      watch: false,
      max_memory_restart: "300M",
      env: {
        NODE_ENV: "production"
      }
    }
  ]
};
