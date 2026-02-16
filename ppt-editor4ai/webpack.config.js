/* eslint-disable no-undef */

const path = require("path");
const devCerts = require("office-addin-dev-certs");
const CopyWebpackPlugin = require("copy-webpack-plugin");
const HtmlWebpackPlugin = require("html-webpack-plugin");
const webpack = require("webpack");
const Dotenv = require("dotenv-webpack");

const urlDev = "https://localhost:3003/";

async function getHttpsOptions() {
  const httpsOptions = await devCerts.getHttpsServerOptions();
  return { ca: httpsOptions.ca, key: httpsOptions.key, cert: httpsOptions.cert };
}

module.exports = async (env, options) => {
  const dev = options.mode === "development";

  // 加载对应环境的 .env 文件，供 webpack config 层面使用
  const envFile = dev ? ".env.development" : ".env.production";
  require("dotenv").config({ path: path.resolve(__dirname, envFile) });

  const urlProd = process.env.DEPLOY_URL || "https://office4ai.turingfocus.cn/ppt/";
  const config = {
    devtool: "source-map",
    entry: {
      // 精简的 modern polyfill（针对现代浏览器优化）
      'polyfill-modern': [
        'core-js/features/promise/finally',
        'core-js/features/string/match-all',
        'core-js/features/array/flat',
        'core-js/features/array/flat-map',
      ],
      react: ["react", "react-dom"],
      socketio: "./src/socketio/client.ts",
      taskpane: {
        import: ["./src/taskpane/index.tsx"],
        dependOn: ["react", "socketio"],
      },
      commands: "./src/commands/commands.ts",
    },
    output: {
      clean: true,
      publicPath: dev ? "/" : (process.env.PUBLIC_PATH || "/ppt/"),
    },
    optimization: {
      runtimeChunk: 'single',
      splitChunks: {
        chunks: 'all',
        maxInitialRequests: 20,
        maxAsyncRequests: 20,
        cacheGroups: {
          // React 核心库
          'react-vendor': {
            test: /[\\/]node_modules[\\/](react|react-dom|scheduler)[\\/]/,
            name: 'react-vendor',
            priority: 40,
            reuseExistingChunk: true,
          },
          // Socket.IO 库
          'socketio-vendor': {
            test: /[\\/]node_modules[\\/](socket\.io-client|engine\.io-client)[\\/]/,
            name: 'socketio-vendor',
            priority: 35,
            reuseExistingChunk: true,
          },
          // FluentUI 核心组件（不包括图标）
          'fluentui-vendor': {
            test: /[\\/]node_modules[\\/]@fluentui[\\/]react-components[\\/]/,
            name: 'fluentui-vendor',
            priority: 30,
            reuseExistingChunk: true,
          },
          // 常用图标（预加载）
          'icons-common': {
            test: /[\\/]node_modules[\\/]@fluentui[\\/]react-icons[\\/].*\/(Home|Add|Delete|Edit|Search|Navigation|Dismiss|ChevronDown)\d+Regular/,
            name: 'icons-common',
            priority: 25,
            enforce: true,
          },
          // 其他图标（懒加载）
          'icons-lazy': {
            test: /[\\/]node_modules[\\/]@fluentui[\\/]react-icons[\\/]/,
            name: 'icons-lazy',
            priority: 20,
            reuseExistingChunk: true,
          },
          // 其他第三方库
          'vendor': {
            test: /[\\/]node_modules[\\/]/,
            name: 'vendor',
            priority: 10,
            reuseExistingChunk: true,
            minChunks: 2,
          },
          // 共享代码
          'common': {
            minChunks: 2,
            priority: 5,
            reuseExistingChunk: true,
          },
        },
      },
    },
    resolve: {
      extensions: [".ts", ".tsx", ".html", ".js"],
      symlinks: true,
      alias: {
        '@': path.resolve(__dirname, 'src'),
      },
      fallback: {
        "es6-promise": require.resolve("es6-promise"),
      },
    },
    module: {
      rules: [
        {
          test: /\.ts$/,
          exclude: /node_modules/,
          use: {
            loader: "babel-loader",
          },
        },
        {
          test: /\.tsx?$/,
          exclude: /node_modules/,
          use: ["ts-loader"],
        },
        {
          test: /\.html$/,
          exclude: /node_modules/,
          use: "html-loader",
        },
        {
          test: /\.(png|jpg|jpeg|ttf|woff|woff2|gif|ico)$/,
          type: "asset/resource",
          generator: {
            filename: "assets/[name][ext][query]",
          },
        },
      ],
    },
    plugins: [
      // 环境变量加载
      new Dotenv({
        path: `.env.${options.mode || 'development'}`,
        safe: '.env.example',
        systemvars: true,
        silent: false,
      }),
      new HtmlWebpackPlugin({
        filename: "taskpane.html",
        template: "./src/taskpane/taskpane.html",
        chunks: ["polyfill-modern", "react", "socketio", "taskpane"],
      }),
      new CopyWebpackPlugin({
        patterns: [
          {
            from: "assets/*",
            to: "assets/[name][ext][query]",
          },
          {
            from: "manifest*.xml",
            to: "[name]" + "[ext]",
            transform(content) {
              if (dev) {
                return content;
              } else {
                return content.toString().replace(new RegExp(urlDev, "g"), urlProd);
              }
            },
          },
        ],
      }),
      new HtmlWebpackPlugin({
        filename: "commands.html",
        template: "./src/commands/commands.html",
        chunks: ["polyfill-modern", "commands"],
      }),
      new webpack.ProvidePlugin({
        Promise: ["es6-promise", "Promise"],
      }),
    ],
    devServer: {
      hot: true,
      headers: {
        "Access-Control-Allow-Origin": "*",
      },
      server: {
        type: "https",
        options: env.WEBPACK_BUILD || options.https !== undefined ? options.https : await getHttpsOptions(),
      },
      port: process.env.npm_package_config_dev_server_port || 3000,
      client: {
        overlay: {
          errors: true,
          warnings: false,
          runtimeErrors: (error) => {
            if (error?.message?.includes('ResizeObserver loop')) {
              return false;
            }
            return true;
          },
        },
      },
    },
  };

  return config;
};
