// SPDX-License-Identifier: MIT
pragma solidity ^0.8.20;

contract StudentRecords {
    struct Student {
        uint id;
        string name;
        uint age;
        string department;
    }

    mapping(uint => Student) private students;
    mapping(uint => bool) private studentExists;

    event StudentAdded(uint indexed id, string name, uint age, string department);
    event StudentUpdated(uint indexed id, string name, uint age, string department);

    function addStudent(
        uint _id,
        string memory _name,
        uint _age,
        string memory _department
    ) public {
        require(!studentExists[_id], "Student already exists");
        require(bytes(_name).length > 0, "Name is required");
        require(_age > 0, "Age must be greater than zero");
        require(bytes(_department).length > 0, "Department is required");

        students[_id] = Student(_id, _name, _age, _department);
        studentExists[_id] = true;

        emit StudentAdded(_id, _name, _age, _department);
    }

    function updateStudent(
        uint _id,
        string memory _name,
        uint _age,
        string memory _department
    ) public {
        require(studentExists[_id], "Student does not exist");
        require(bytes(_name).length > 0, "Name is required");
        require(_age > 0, "Age must be greater than zero");
        require(bytes(_department).length > 0, "Department is required");

        students[_id].name = _name;
        students[_id].age = _age;
        students[_id].department = _department;

        emit StudentUpdated(_id, _name, _age, _department);
    }

    function getStudent(uint _id) public view returns (Student memory) {
        require(studentExists[_id], "Student does not exist");
        return students[_id];
    }

    function hasStudent(uint _id) public view returns (bool) {
        return studentExists[_id];
    }
}
