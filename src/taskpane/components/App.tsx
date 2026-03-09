import * as React from "react";
import {useState, useRef} from "react";


/*global Word */

//URL of the clients existing backend service
const API_BASE = "https://citation-service-759083008215.us-east1.run.app";  //note: contents of this source file seemed to be blocked

//define shape of citation
interface Citation {
  id: string; //citation id 
  selectedText: string; //text the user highlighted
  source_id: string;  //from backend
  citation_text: string; //formatted citation (from backend)
  confidence?: number; //code will return error if confidence is < 0.3 (set to optional)
  url: string; //source URL
}

//Main UI component
const App: React.FC = () => {
  const [citations, setCitations] = useState<Citation[]>([]); //initialzes empty list of Citation objects
  const citationCounter = useRef(0); //set citation counter to generate unique ID's
  const[isLoading, setIsLoading] = useState(false); //initialzes to false (app is not waiting for API)
  const [errorMessage, setErrorMessage] = useState(""); //initializes empty error message
  const [statusMessage, setStatusMessage] = useState(""); //initalizes empty status message


//function to read selection, call API, and highlight text
  const handleAnalyze = async () => {
    setErrorMessage(""); //clear previous error
    setStatusMessage(""); //clear previous statuc message

    //read the selected text from word
    let selectedText = ""; //initalize selected text variable to empty string
    try{
      await Word.run(async (context) => { //open connection to Word
        const selection = context.document.getSelection(); //create reference to selected text
        selection.load("text"); //requst the text from the file
        await context.sync(); //fills selectedText with selected text from word
        selectedText = selection.text.trim(); //removes excess spacing and stores
      });
    } catch (e) {
      setErrorMessage ("Could not read selection");
      return; 
    }

    //ensure selection text isn't empty
    if (!selectedText){
      setErrorMessage("Please select text from document.");
      return;
    }

    //call to backend API
    setIsLoading(true); //shows reader that code is loading (the something is happening)

//   //temporay tester code
//   const useMock = true;
//   if (useMock) {
//   setIsLoading(false);
//   const mockCitation = {
//     source_id: "src_001",
//     citation_text: "TrustOps Policy Handbook, Section 3.2 - Escalation Matrix",
//     confidence: 0.92,
//     url: "https://example.com/trustops-handbook",
//   };
  
//   // highlight text in Word
//   try {
//     await Word.run(async (context) => {
//       const selection = context.document.getSelection();
//       selection.font.highlightColor = "Yellow";
//       await context.sync();
//     });
//   } catch (e) {
//     console.warn("Could not highlight:", e);
//   }

//   // save to list
//   const newCitation: Citation = {
//     id: Date.now().toString(),
//     selectedText: selectedText,
//     source_id: mockCitation.source_id,
//     citation_text: mockCitation.citation_text,
//     url: mockCitation.url,
//   };
//   setCitations((prev) => [newCitation, ...prev]);
//   setStatusMessage(`Citation added for: "${selectedText.substring(0, 40)}..."`);
//   return;  // skip the real API call
// }
// //end tester code

    let citationData; //variable to store response
    try {
      const response = await fetch(`${API_BASE}/analyze`, { //call to the backend server 
        method: "POST", //writting to server
        headers: {"Content-Type": "application/json"}, 
        body: JSON.stringify({ //converts object into string
          text: selectedText,
          document_id: "trustops-handbook-v1",
          user_id: "candidate_1",
        }),
      });

       if (!response.ok) { //check for error
        const errBody = await response.json();
        throw new Error(errBody.error || "API returned an error.");
      } 

      citationData = await response.json(); //reads the response body and converts from JSON back to JavaScript object
      console.log("API Response:", citationData);
    } catch (e:any) {
      setIsLoading(false);
      setErrorMessage(`API Error: ${e.message}. Please try again.`);
      return;
    }
    setIsLoading(false); //turns off loading spinner
    
    //check for low-confidence or null response
    if (!citationData.citation_text || citationData.confidence < 0.3){
      setErrorMessage("Unable to generate citation. Try changing selection");
      return;
    }

    //highlight text in Word and insert a comment
    try {
      await Word.run(async (context) => {
        const selection = context.document.getSelection(); //get selected text

        //highlight in yellow
        selection.font.highlightColor = "Yellow";
        await context.sync(); //apply change in Word
      });
    } catch (e) {
      //still save citation to panel if highlighting fails
      console.warn("Could not highlight text:", e);
    }

    //save citation to in memory list
    //create new citation object
    citationCounter.current += 1; //increment citation counter from unique ID    
    const newCitation: Citation = {
      id: citationCounter.current.toString(),
      selectedText: selectedText,
      source_id: citationData.source_id,
      citation_text: citationData.citation_text,
      url: citationData.url || "", //either use URL or empty string if URL doesn't exist 
    };

    setCitations((prev) => [newCitation, ...prev]); //add to top of list
    setStatusMessage(`Citation added for: "${selectedText.substring(0, 40)}..."`);
  };

  //clicking citation entry reselects the associated text in the document (bonus)
  const citationClick = async (citation: Citation) => {
    try {
      await Word.run(async (context) => {
        //search for the text in the document
        const results = context.document.body.search(citation.selectedText,{
          matchCase: false, //ignore case
          matchWholeWord: false, //allow for parial matches
        });
        results.load ("items"); //request the search results
        await context.sync(); //fetch items

        if (results.items.length > 0){
          results.items[0].select(); //select the first match
          await context.sync();
          setStatusMessage (`Reselected: "${citation.selectedText.substring(0,40)}"`);
        } else {
          setStatusMessage("Text not found"); //if text is not in document
        }
      });
    } catch (e) {
      setErrorMessage("Could not reselect text in document");
    }
  };

  //remove citation button - removes citation from list and yellow highlight (bonus)
const removeCitation = async (citation: Citation) => {
  try {
    await Word.run(async (context) => {
      const results = context.document.body.search(citation.selectedText, {
        matchCase: false, //ignore case
      });
      results.load("items"); //request search results
      await context.sync(); //fetch items

      if (results.items.length > 0) {
        results.items[0].font.highlightColor = "None"; //remove yellow highlight
        await context.sync();
      }
    });
  } catch (e) {
    console.warn("Could not remove highlight");
  }
  //still remove citation from list (whether highlist was removed or not)
  setCitations((prev) => prev.filter((c) => c.id !== citation.id));
  setStatusMessage("Citation removed");
};

  //what is diplayed in the task pane
  return (
    <div style={styles.container}>
      {/* Header */}
      <div style={styles.header}>
        <h2 style={styles.title}>Citation Assist</h2>
        <p style={styles.subtitle}>Highlight text, then click Analyze</p>
      </div>

      {/* Analyze Button */}
      <button
        style={isLoading ? { ...styles.button, ...styles.buttonDisabled } : styles.button}
        onClick={handleAnalyze}
        disabled={isLoading}
      >
        {isLoading ? "Analyzing..." : "Analyze Selection"}
      </button>

      {/* Error Message */}
      {errorMessage && (
        <div style={styles.errorBox}>
          ⚠️ {errorMessage}
        </div>
      )}

      {/* Status Message */}
      {statusMessage && !errorMessage && (
        <div style={styles.statusBox}>
          ✔ {statusMessage}
        </div>
      )}

      {/* Citation List */}
      <div style={styles.listHeader}>
        <strong>Citations ({citations.length})</strong>
      </div>

      <div style={styles.citationList}>
        {citations.length === 0 && (
          <p style={styles.emptyState}>No citations yet. Select text and click Analyze.</p>
        )}

        {citations.map((citation) => (
          <div key={citation.id} style={styles.citationCard}>
            {/* Clicking the card re-selects the text */}
            <div
              style={styles.citationTextPreview}
              onClick={() => citationClick(citation)}
              title="Click to re-select this text in document"
            >
              <em>"{citation.selectedText.substring(0, 60)}{citation.selectedText.length > 60 ? "..." : ""}"</em>
            </div>

            <div style={styles.citationBody}>
              <strong>{citation.citation_text}</strong>
            </div>

            <div style={styles.citationMeta}>
              <span>ID: {citation.source_id}</span>
            </div>

            {citation.url && (
              <a href={citation.url} target="_blank" rel="noreferrer" style={styles.link}>
                View Source ↗
              </a>
            )}

            {/* Remove button */}
            <button
              style={styles.removeButton}
              onClick={() => removeCitation(citation)}
            >
              Remove
            </button>
          </div>
        ))}
      </div>
    </div>
  );
};

//define styles
const styles: { [key: string]: React.CSSProperties} = {
  container: {
    fontFamily: "Segoe UI, sans-serif",
    padding: "16px",
    display: "flex",
    flexDirection: "column",
    gap: "12px",
    backgroundColor: "#EFEFE9",
    minHeight: "100vh",
  },
  header: {
    borderBottom: "2px solid #959D90",
    paddingBottom: "10px",
  },
  title: {
    margin: 0,
    color: "#523d35",
    fontSize: "18px",
  },
  subtitle: {
    margin: "4px 0 0 0",
    color: "#806a54",
    fontSize: "12px",
  },
  button: {
    backgroundColor: "#523d35",
    color: "white",
    border: "none",
    borderRadius: "4px",
    padding: "10px 16px",
    fontSize: "14px",
    cursor: "pointer",
    fontWeight: "bold",
  },
  buttonDisabled: {
    backgroundColor: "#bba58f",
    cursor: "not-allowed",
  },
  errorBox: {
    backgroundColor: "#d98b8b",
    border: "1px solid #d98b8b",
    borderRadius: "4px",
    padding: "10px 12px",
    color: "#5b2b2b",
    fontSize: "13px",
    },
  statusBox: {
    backgroundColor: "#22302a",
    border: "1px solid #22302a",
    borderRadius: "4px",
    padding: "8px 12px",
    color: "#adc0b0",
    fontSize: "13px",
  },
  listHeader: {
    fontSize: "14px",
    color: "#22302a",
    borderBottom: "1px solid #959d90",
    paddingBottom: "6px",
  },
  emptyState: {
    color: "#959d90",
    fontSize: "13px",
    textAlign: "center",
    marginTop: "20px",
  },
  citationCard: {
    backgroundColor: "white",
    border: "1px solid #EFEFE9",
    borderRadius: "6px",
    padding: "10px",
    display: "flex",
    flexDirection: "column",
    gap: "6px",
    boxShadow: "0 1px 3px rgba(0,0,0,0.08)",
  },
  citationTextPreview: {
    color: "#22302a",
    cursor: "pointer",
    fontSize: "12px",
    textDecoration: "underline",
  },
  citationBody: {
    fontSize: "13px",
    color: "#22302a",
  },
  citationMeta: {
    display: "flex",
    justifyContent: "space-between",
    fontSize: "11px",
    color: "#959d90",
  },
  link: {
    color: "#523d35",
    fontSize: "12px",
  },
  removeButton: {
    alignSelf: "flex-end",
    backgroundColor: "transparent",
    border: "1px solid #5b2b2b",
    color: "#5b2b2b",
    borderRadius: "4px",
    padding: "3px 8px",
    cursor: "pointer",
    fontSize: "11px",
  },
};


    
export default App;