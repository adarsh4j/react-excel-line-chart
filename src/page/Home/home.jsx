import React from "react";
import { Link } from "react-router-dom";
import "./home.css";

const Home = () => (
  <main className="home-page">
    <header className="home-nav">
      <Link className="brand" to="/" aria-label="Chartly home">
        <span className="brand-mark" aria-hidden="true">↗</span>
        <span>Chartly</span>
      </Link>
    </header>

    <section className="home-hero">
      <div className="hero-copy">
        <p className="hero-eyebrow">Excel data to line charts</p>
        <h1>Make a line chart<br />from your <span>Excel</span> data.</h1>
        <p className="hero-description">
          Choose a workbook to chart its first worksheet. Your file is read in
          the browser and isn’t uploaded to a server.
        </p>
        <Link className="hero-cta" to="/dashboard">Open chart tool <span aria-hidden="true">→</span></Link>
      </div>

      <div className="sample-preview" aria-label="Example spreadsheet converted into a line chart">
        <div className="sample-preview-heading">
          <div>
            <h2>From worksheet to chart</h2>
          </div>
          <span>Excel</span>
        </div>
        <div className="sample-flow">
          <table>
            <thead>
              <tr><th>Month</th><th>Sales</th><th>Costs</th></tr>
            </thead>
            <tbody>
              <tr><td>Jan</td><td>120</td><td>80</td></tr>
              <tr><td>Feb</td><td>145</td><td>92</td></tr>
              <tr><td>Mar</td><td>132</td><td>88</td></tr>
              <tr><td>Apr</td><td>168</td><td>105</td></tr>
            </tbody>
          </table>
          <span className="sample-arrow" aria-hidden="true">→</span>
          <div className="sample-chart" aria-label="Sales and costs line chart">
            <p>Line chart</p>
            <svg viewBox="0 0 170 120" role="img" aria-label="Sales and costs trends from January through April">
              <path className="sample-chart-grid" d="M8 20H162 M8 50H162 M8 80H162 M8 110H162" />
              <path className="sample-line-sales" d="M10 80 L60 55 L110 66 L160 28" />
              <path className="sample-line-costs" d="M10 105 L60 90 L110 96 L160 74" />
            </svg>
            <div className="sample-chart-legend">
              <span><i className="legend-purple" />Sales</span>
              <span><i className="legend-green" />Costs</span>
            </div>
          </div>
        </div>
        <p className="sample-preview-note">The worksheet’s numeric columns become chart lines.</p>
      </div>
    </section>

    <section className="home-features" aria-label="How to make a chart">
      <div className="feature-item"><span>1</span><p>Choose an Excel workbook</p></div>
      <div className="feature-item"><span>2</span><p>We chart its numeric columns</p></div>
      <div className="feature-item"><span>3</span><p>Explore or download the chart</p></div>
    </section>
  </main>
);

export default Home;
